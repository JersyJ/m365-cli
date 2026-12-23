# Architecture and code rules

## Structure

```
src/m365_cli/
  cli.py, mcp_server.py   front-ends; they use only the enabled features
  core/                   shared parts: settings, errors, refs, paging, send log, text, markup and time helpers
  backends/browser/       the dedicated browser: DevTools connection, page script (hook.js), shared PageSession
  backends/teams/         Teams session (a tab of the browser)
  backends/outlook_web/   Outlook on the web session (a tab of the browser): REST API and service.svc
  backends/fake/          fake transport (overrides PageSession._call on JSON state) and synthetic test data
  features/<name>/        service.py, models.py, rules.py, render.py, cli.py, mcp.py
```

## Rules

* A feature uses `core` and `backends`. A feature never uses another feature, except the `briefing` aggregator, which calls the feature services of mail, calendar and Teams and degrades gracefully when one is disabled or unavailable.
* `service.py` implements the feature operations directly against `OutlookWebSession` or `TeamsSession`.
* `rules.py` has pure domain logic. `render.py` makes the short text.
* `cli.py` and `mcp.py` are thin adapters. They do not contain logic.
* A backend starts at its first use. A command that does not use the browser never starts it.

## The browser backends (Teams, Outlook on the web)

The tool starts a separate browser profile with a DevTools port on 127.0.0.1 and background-throttling/sleeping-tabs disabled. Teams and Outlook on the web each have one tab.
A page script (`hook.js`) keeps the tokens that the web app gets for your home account, suppresses `beforeunload` dialogs, and runs our `fetch()` calls with `AbortSignal.timeout` and `redirect: 'manual'` inside the tab, so the tokens never leave the browser.
`Browser` owns the shared browser process, tab discovery, WSL bridge, window visibility, and SSO extension check; `PageSession` owns one tab's CDP connection, hook lifecycle, 401 token renewal (coalesced across concurrent callers), 429 retry backoff, single-retry on timed-out GET requests, and chunked uploads.
In Teams, the tool calls the service addresses from the service map of your account; in Outlook, only the tab's own origin.

Outlook on the web: the REST API (`/api/beta`) for most calls, `service.svc` where REST notifies people or cannot do it.
Refs hold immutable ids and the mailbox, so they survive moves and sending.
A meeting is created through REST without attendees; attendees and later changes go through `service.svc` with `SendToNone`.
A REST change to a meeting with attendees sends an update at once, so the tool never makes one.

## The fake backend

The fake backend intercepts calls at the single `PageSession._call` transport seam (`backends/fake/transport.py`), backed by one JSON file (`FakeStore`), and never sends.
Both unit tests and evaluations (`m365 mcp --fake-state …`) run the real feature services end-to-end through this transport. The fake backend loads only with `--fake-state` or `backend = "fake"`.

## Add a feature

1. Make the directory `src/m365_cli/features/<name>/` with the files of the structure above.
2. In `__init__.py`, export `FEATURE = Feature(name=..., help=..., build_cli=..., register_mcp=...)`.
3. Do nothing more. The front-ends find the feature automatically.

To remove a feature, add its name to `disabled_features`, or delete its directory.

## Rules for code text

* Do not write `#` comments. Write docstrings.
* Only an `__init__.py` file has a module docstring.
* ruff (`D` rules, Google convention) and pyrefly check the code.
