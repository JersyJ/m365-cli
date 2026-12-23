"""People feature: contact cards and availability / out-of-office from the Exchange address book."""

from m365_cli.core.feature import lazy_feature

FEATURE = lazy_feature(
    name="people",
    help="Look up colleagues and their availability / out of office.",
)
