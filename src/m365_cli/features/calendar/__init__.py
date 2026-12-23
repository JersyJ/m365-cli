"""Calendar feature: events, invitations (draft/send/update/cancel), responses, common free time."""

from m365_cli.core.feature import lazy_feature
from m365_cli.core.timeutil import WHEN_FORMATS

FEATURE = lazy_feature(
    name="calendar",
    help="Events, invitations, responses and free time.",
    instructions=(
        f"Calendar: event refs look like e:GONY74V. Times accept {WHEN_FORMATS}. "
        "cal_draft and cal_update save without notifying anyone; cal_send, cal_respond and cal_cancel "
        "notify other people, so call them only after explicit user approval."
    ),
)
