(() => {
  const VERSION = 17;
  if (window.__m365cli && window.__m365cli.version === VERSION) return;

  window.addEventListener('beforeunload', (e) => {
    e.stopImmediatePropagation();
  }, true);

  const bearers = new Map();
  const skypes = new Map();
  const people = new Map();
  const OUTLOOK_AUD = 'https://outlook.office.com';
  let outlookOwner = null;
  const originalFetch = window.fetch.bind(window);

  const claimsOf = (bearer) => {
    try {
      const payload = bearer.split(' ')[1].split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      const bytes = Uint8Array.from(atob(payload), (c) => c.charCodeAt(0));
      return JSON.parse(new TextDecoder().decode(bytes));
    } catch {
      return null;
    }
  };

  const keepBearer = (value) => {
    if (!value || !/^Bearer /i.test(value)) return;
    const claims = claimsOf(value);
    if (!claims || !claims.aud || !claims.tid) return;
    const key = claims.tid + '|' + claims.aud;
    const exp = Number(claims.exp || 0) * 1000;
    const old = bearers.get(key);
    if (!old || old.exp <= exp) bearers.set(key, { value, exp });
    if (claims.aud === OUTLOOK_AUD && claims.oid) outlookOwner = claims.oid;
    if (claims.oid && !people.has(claims.oid)) {
      people.set(claims.oid, {
        oid: claims.oid,
        tid: claims.tid,
        name: claims.name,
        upn: claims.upn || claims.unique_name || claims.preferred_username,
      });
    }
  };

  const headerOf = (headers, name) => {
    if (!headers) return null;
    try {
      return new Headers(headers).get(name);
    } catch {
      return null;
    }
  };

  const watchResponse = (url, response, authorization) => {
    if (/\/authsvc\/v1\.0\/authz/.test(url)) {
      const claims = authorization ? claimsOf(authorization) : null;
      response.clone().json().then((j) => {
        if (claims && claims.tid && j && j.tokens && j.tokens.skypeToken) {
          skypes.set(claims.tid, {
            value: j.tokens.skypeToken,
            exp: Date.now() + Number(j.tokens.expiresIn || 3600) * 1000,
          });
        }
      }).catch(() => {});
    } else if (/\/oauth2\/v2\.0\/token/.test(url)) {
      response.clone().json().then((j) => {
        if (j && j.access_token) keepBearer('Bearer ' + j.access_token);
      }).catch(() => {});
    }
  };

  window.fetch = async function (input, init) {
    const url = typeof input === 'string' ? input : (input && input.url) || String(input);
    const headers = (init && init.headers) || (input instanceof Request ? input.headers : null);
    const authorization = headerOf(headers, 'authorization');
    keepBearer(authorization);
    const response = await originalFetch(input, init);
    watchResponse(url, response, authorization);
    return response;
  };

  const xhrHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.setRequestHeader = function (name, value) {
    if (String(name).toLowerCase() === 'authorization') keepBearer(value);
    return xhrHeader.apply(this, arguments);
  };

  const keyFor = (suffix) => Object.keys(localStorage).find((k) => k.endsWith(suffix)) || null;
  let primaryKey = null;
  let serviceKey = null;

  const readKey = (key) => {
    if (!key) return null;
    const raw = localStorage.getItem(key);
    if (raw === null) return null;
    try {
      const parsed = JSON.parse(raw);
      return parsed && parsed.item !== undefined ? parsed.item : parsed;
    } catch {
      return null;
    }
  };

  const primaryId = () => {
    let value = readKey(primaryKey);
    if (value === null) {
      primaryKey = keyFor('.PrimaryUserId.PrimaryUserId');
      value = readKey(primaryKey);
    }
    return typeof value === 'string' ? value : null;
  };

  const me = () => {
    const id = primaryId() || outlookOwner;
    return id ? people.get(id) || null : null;
  };

  const oneDrive = () => {
    const user = me();
    if (!user) return null;
    const account = user.oid + '.' + user.tid;
    for (const key of Object.keys(localStorage)) {
      if (!key.startsWith('msal.') || !key.includes(account) || !key.includes('|' + user.tid + '|')) continue;
      const found = key.match(/https:\/\/[a-z0-9-]+-my\.sharepoint\.com/i);
      if (found) return found[0].toLowerCase();
    }
    return null;
  };

  const serviceMap = () => {
    const id = primaryId();
    if (!id) return {};
    let value = readKey(serviceKey);
    if (value === null || !serviceKey || !serviceKey.includes('.' + id + '.')) {
      serviceKey = keyFor('.' + id + '.Discover.DISCOVER-REGION-GTM');
      value = readKey(serviceKey);
    }
    return value && typeof value === 'object' ? value : {};
  };

  const FIXED = {
    substrate: 'https://substrate.office.com',
    presence: 'https://presence.teams.microsoft.com',
  };

  const baseOf = (service) => {
    if (service === 'self') return location.origin;
    if (FIXED[service]) return FIXED[service];
    if (/^https:\/\//.test(service)) return service.replace(/\/$/, '');
    const value = serviceMap()[service];
    return typeof value === 'string' && /^https:\/\//.test(value) ? value.replace(/\/$/, '') : null;
  };

  const status = () => {
    const now = Date.now();
    const user = me();
    const tid = user && user.tid;
    const own = {};
    for (const [key, t] of bearers) {
      const [tenant, aud] = key.split('|');
      if (tenant === tid) own[aud] = Math.round((t.exp - now) / 1000);
    }
    const skype = tid ? skypes.get(tid) : null;
    return {
      version: VERSION,
      skype: skype ? Math.round((skype.exp - now) / 1000) : null,
      bearers: own,
      accounts: skypes.size,
      chatService: baseOf('chatServiceAfd'),
      oneDrive: oneDrive(),
      me: user,
      url: location.origin,
    };
  };

  const isFresh = (token) => Boolean(token && (!token.exp || token.exp > Date.now() + 30000));

  const call = async (req) => {
    const user = me();
    if (!user) return { status: 0, error: 'no-token account' };
    const base = baseOf(req.service);
    if (!base) return { status: 0, error: 'unknown service ' + req.service };
    const headers = Object.assign({ Accept: 'application/json' }, req.headers || {});
    for (const auth of req.auth || []) {
      if (auth === 'skype' || auth === 'ams') {
        const skype = skypes.get(user.tid);
        if (!isFresh(skype)) return { status: 0, error: 'no-skype-token' };
        if (auth === 'ams') {
          headers['Authorization'] = 'skype_token ' + skype.value;
        } else {
          headers['Authentication'] = 'skypetoken=' + skype.value;
          headers['x-skypetoken'] = skype.value;
        }
      } else {
        const token = bearers.get(user.tid + '|' + auth);
        if (!isFresh(token)) return { status: 0, error: 'no-token ' + auth };
        headers['Authorization'] = token.value;
      }
    }
    const init = {
      method: req.method || 'GET',
      headers,
      credentials: 'omit',
      redirect: req.binary ? 'follow' : 'manual',
      signal: AbortSignal.timeout(req.timeoutMs || 25000),
    };
    if (req.bodyBase64) {
      init.body = Uint8Array.from(atob(req.bodyBase64), (c) => c.charCodeAt(0));
    } else if (req.body !== undefined && req.body !== null) {
      init.body = typeof req.body === 'string' ? req.body : JSON.stringify(req.body);
      if (!headers['Content-Type']) headers['Content-Type'] = 'application/json';
    }
    try {
      const response = await originalFetch(base + req.path, init);
      if (
        response.type === 'opaqueredirect' ||
        (response.status >= 300 && response.status < 400) ||
        (response.url && /^https?:\/\/login\.(microsoftonline|microsoft|live)\.com\b/i.test(response.url))
      ) {
        return { status: 401, body: 'redirected to sign-in' };
      }
      const out = { status: response.status, retryAfter: response.headers.get('Retry-After') };
      if (req.binary) {
        const bytes = new Uint8Array(await response.arrayBuffer());
        let binary = '';
        for (let i = 0; i < bytes.length; i += 0x8000) {
          binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
        }
        out.base64 = btoa(binary);
      } else {
        out.body = await response.text();
      }
      return out;
    } catch (e) {
      const timedOut = Boolean(e && (e.name === 'TimeoutError' || e.name === 'AbortError'));
      return { status: 0, error: String((e && e.message) || e), timeout: timedOut };
    }
  };

  const callMany = async (reqs, limit = 6) => {
    const out = new Array(reqs.length);
    let next = 0;
    const worker = async () => {
      while (next < reqs.length) {
        const i = next++;
        out[i] = await call(reqs[i]);
      }
    };
    const count = Math.min(Math.max(1, limit || 6), reqs.length);
    await Promise.all(Array.from({ length: count }, worker));
    return out;
  };

  Object.defineProperty(window, '__m365cli', {
    value: Object.freeze({ version: VERSION, status, call, callMany }),
    configurable: true,
  });
})();
