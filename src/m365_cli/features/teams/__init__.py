"""Teams feature: find and read chats, then draft and send messages and replies.

The real backend calls the Teams web APIs from inside the signed-in Teams tab of a dedicated browser
(see `m365_cli.backends.teams`); the tokens never leave the browser.
"""

from m365_cli.core.feature import lazy_feature

FEATURE = lazy_feature(
    name="teams",
    help="Teams chats, channels and presence: find, read, draft, send, status.",
    instructions=(
        "Teams: chat refs look like c:7KQ2PXA, message refs p:…, image refs i:… (look at one with "
        "teams_image), draft refs d:…. Tools accept a chat as a ref or by name (chat title, or the person "
        "of a 1:1 chat). Sending is two-step: teams_draft returns a preview; show it to the user and call "
        "teams_send only after they explicitly approve."
    ),
)
