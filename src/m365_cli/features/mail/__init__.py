"""Mail feature: find, read, draft/send (new, reply, reply-all, forward), flag/move/delete, attachments."""

from m365_cli.core.feature import lazy_feature

FEATURE = lazy_feature(
    name="mail",
    help="Read, search, compose and manage mail.",
    instructions=(
        "Mail: refs like m:7KQ2PXA come from mail_find. Sending is two-step: mail_draft returns a preview; "
        "show it to the user and call mail_send only after they explicitly approve. For many mails at once "
        "use mail_digest (overview) and mail_update with `where` (bulk changes) instead of one call per mail."
    ),
)
