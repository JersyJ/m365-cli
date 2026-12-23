from datetime import datetime, time, timedelta

import pytest

from m365_cli.core.errors import InvalidInputError
from m365_cli.core.timeutil import fmt, parse_since, parse_when

MONDAY_AFTERNOON = datetime(2026, 11, 9, 15, 30)
BASE = MONDAY_AFTERNOON


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("2026-11-12 09:30", datetime(2026, 11, 12, 9, 30)),
        ("2026-11-12", datetime(2026, 11, 12)),
        ("today", datetime(2026, 11, 9)),
        ("tomorrow 14:00", datetime(2026, 11, 10, 14, 0)),
        ("tomorrow 9", datetime(2026, 11, 10, 9, 0)),
        ("fri 9:30", datetime(2026, 11, 13, 9, 30)),
        ("mon", datetime(2026, 11, 16)),
        ("monday", datetime(2026, 11, 16)),
        ("14:00", datetime(2026, 11, 9, 14, 0)),
        ("+2h", BASE + timedelta(hours=2)),
        ("-3d", BASE - timedelta(days=3)),
        ("now", BASE),
    ],
)
def test_parse_when(text: str, expected: datetime) -> None:
    assert parse_when(text, base=BASE) == expected


def test_same_weekday_means_next_week() -> None:
    assert parse_when("mon", base=MONDAY_AFTERNOON) == datetime(2026, 11, 16)


def test_parse_when_default_time() -> None:
    assert parse_when("tomorrow", base=BASE, default_time=time(8)) == datetime(2026, 11, 10, 8)


@pytest.mark.parametrize("bad", ["", "someday", "monopoly", "sunken", "tomorrow 25:00", "a b c"])
def test_parse_when_rejects_garbage(bad: str) -> None:
    with pytest.raises(InvalidInputError):
        parse_when(bad, base=BASE)


def test_parse_since_relative_means_ago() -> None:
    assert parse_since("2d", base=BASE) == BASE - timedelta(days=2)
    assert parse_since("yesterday", base=BASE) == datetime(2026, 11, 8)


def test_fmt_is_compact_relative_to_base() -> None:
    assert fmt(datetime(2026, 11, 9, 8, 5), base=BASE) == "08:05"
    assert fmt(datetime(2026, 11, 10, 8, 5), base=BASE) == "Tue 11-10 08:05"
    assert fmt(datetime(2026, 1, 2, 8, 5), base=BASE) == "2026-01-02 08:05"
    assert fmt(None) == "-"
