from __future__ import annotations

import concurrent.futures as cf
import contextlib
from datetime import datetime, timedelta
from typing import TYPE_CHECKING

from m365_cli.core.errors import M365Error
from m365_cli.core.timeutil import fmt, now

if TYPE_CHECKING:
    from m365_cli.core.context import AppContext

_UNAVAILABLE = "{title}: unavailable ({reason})"


def briefing(ctx: AppContext) -> str:
    """A cross-feature 'what needs me today' summary: meetings, mail and Teams.

    Outlook (calendar + mail) and Teams run concurrently on their separate browser tabs. Each section
    is skipped when disabled and degrades to a short note when its backend is unavailable.
    """
    disabled = set(ctx.settings.disabled_features)
    moment = now()
    want_cal = "calendar" not in disabled
    want_mail = "mail" not in disabled
    want_teams = "teams" not in disabled

    def outlook_sections() -> list[str]:
        if want_cal and want_mail:
            with contextlib.suppress(M365Error):
                ctx.outlook_web.warm_profile()
        out: list[str] = []
        if want_cal:
            out.append(_calendar(ctx, moment))
        if want_mail:
            out.append(_mail(ctx, moment))
        return out

    sections = [f"Briefing for {fmt(moment)}"]
    if (want_cal or want_mail) and want_teams:
        if not ctx.is_fake:
            from m365_cli.backends.outlook_web.session import OUTLOOK_URL
            from m365_cli.backends.teams.session import TEAMS_URL

            with contextlib.suppress(M365Error):
                ctx.browser.ensure_open(OUTLOOK_URL, TEAMS_URL)
        with cf.ThreadPoolExecutor(max_workers=2) as pool:
            outlook_fut = pool.submit(outlook_sections)
            teams_fut = pool.submit(_teams, ctx)
            sections += outlook_fut.result()
            sections.append(teams_fut.result())
    else:
        sections += outlook_sections()
        if want_teams:
            sections.append(_teams(ctx))
    return "\n\n".join(s for s in sections if s)


def _calendar(ctx: AppContext, moment: datetime) -> str:
    from m365_cli.features.calendar.service import CalendarService

    start = moment.replace(hour=0, minute=0, second=0, microsecond=0)
    try:
        page = CalendarService(ctx).find(start, start + timedelta(days=1), limit=20)
    except M365Error as exc:
        return _UNAVAILABLE.format(title="Today's meetings", reason=exc)
    upcoming = [e for e in page.items if e.all_day or e.end >= moment]
    if not upcoming:
        return "Today's meetings: none left today."
    lines = [f"Today's meetings ({len(upcoming)}):"]
    lines += [f"  {fmt(e.start)}-{fmt(e.end, base=e.start)} {e.subject}" for e in upcoming]
    return "\n".join(lines)


def _mail(ctx: AppContext, moment: datetime) -> str:
    from m365_cli.features.mail.service import MailService

    try:
        groups, waiting = MailService(ctx).briefing(
            since=moment - timedelta(days=2), max_items=200, waiting_days=3, waiting_limit=5
        )
    except M365Error as exc:
        return _UNAVAILABLE.format(title="Mail", reason=exc)
    total = sum(g.count for g in groups)
    lines = [f"Unread mail ({total} from {len(groups)} sender(s)):"]
    lines += [f"  {g.sender}: {g.count} - {g.top_subjects[0][0]}" for g in groups[:5] if g.top_subjects]
    if waiting:
        lines.append(f"Waiting on a reply ({len(waiting)}):")
        lines += [f"  {w.subject} -> {w.to} ({w.days}d)" for w in waiting[:5]]
    return "\n".join(lines)


def _teams(ctx: AppContext) -> str:
    from m365_cli.features.teams import render
    from m365_cli.features.teams.service import TeamsService

    try:
        digest = TeamsService(ctx).digest(unread_only=True, limit=10)
    except M365Error as exc:
        return _UNAVAILABLE.format(title="Teams", reason=exc)
    if not digest.mentions and not digest.unread:
        return "Teams: nothing unread and no new mentions."
    return render.digest(digest)
