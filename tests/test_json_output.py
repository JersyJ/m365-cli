from __future__ import annotations

import json

import pytest
from typer.testing import CliRunner

from m365_cli import cli as cli_module
from m365_cli.cli import build_app
from m365_cli.core.context import AppContext

runner = CliRunner()


@pytest.fixture
def app(fake_ctx: AppContext):
    cli_module._RUN.context = fake_ctx
    cli_module._RUN.overrides = {}
    yield build_app()
    cli_module._RUN.context = None


def test_mail_list_read_thread_json(app) -> None:
    listed = runner.invoke(app, ["mail", "list", "-n", "5", "--json"])
    assert listed.exit_code == 0, listed.output
    page = json.loads(listed.output)
    assert isinstance(page["items"], list) and page["items"]
    assert isinstance(page["has_more"], bool)
    first_ref = page["items"][0]["ref"]
    assert first_ref.startswith("m:")

    read = runner.invoke(app, ["mail", "read", first_ref, "--json"])
    assert read.exit_code == 0, read.output
    msg = json.loads(read.output)
    assert msg["ref"] == first_ref
    assert "sender" in msg and "to" in msg and "body" in msg

    thread = runner.invoke(app, ["mail", "thread", first_ref, "--json"])
    assert thread.exit_code == 0, thread.output
    msgs = json.loads(thread.output)
    assert isinstance(msgs, list) and any(m["ref"] == first_ref for m in msgs)


def test_teams_digest_and_read_json(app) -> None:
    digest = runner.invoke(app, ["teams", "digest", "--all", "--json"])
    assert digest.exit_code == 0, digest.output
    data = json.loads(digest.output)
    assert "mentions" in data and "unread" in data
    assert isinstance(data["mentions"], list) and isinstance(data["unread"], list)

    chat_ref = data["unread"][0]["ref"]
    read = runner.invoke(app, ["teams", "read", chat_ref, "-n", "5", "--json"])
    assert read.exit_code == 0, read.output
    page = json.loads(read.output)
    assert page["chat"]["ref"] == chat_ref
    assert isinstance(page["messages"], list) and page["messages"]


def test_calendar_list_json(app) -> None:
    listed = runner.invoke(app, ["calendar", "list", "--from", "today", "--json"])
    assert listed.exit_code == 0, listed.output
    page = json.loads(listed.output)
    assert isinstance(page["items"], list)
    assert isinstance(page["has_more"], bool)
