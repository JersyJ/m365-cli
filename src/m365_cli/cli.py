from __future__ import annotations

import io
import json
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Annotated, Any

import typer
import typer.main
from typer.core import TyperGroup

from m365_cli.core.config import Settings
from m365_cli.core.context import AppContext
from m365_cli.core.errors import M365Error
from m365_cli.core.feature import Feature, discover_features


@dataclass
class _Run:
    """Global options and context of one CLI run."""

    overrides: dict[str, Any] = field(default_factory=dict)
    context: AppContext | None = None


_RUN = _Run()


def _context() -> AppContext:
    if _RUN.context is None:
        _RUN.context = AppContext(Settings.load(**_RUN.overrides))
    return _RUN.context


def _dev_app() -> typer.Typer:
    dev = typer.Typer(help="Developer tools: reset the fake backend.")

    @dev.command("reset-fake")
    def reset_fake(path: Annotated[Path, typer.Argument(help="State file to write.")]) -> None:
        """Write the synthetic test data set to a fake-state file."""
        from m365_cli.backends.fake import write_state
        from m365_cli.backends.fake.fixtures import build_state

        write_state(path, build_state())
        typer.echo(f"Synthetic fake state -> {path}")

    return dev


def _login(ctx: AppContext, *, no_sso: bool) -> None:
    disabled = set(ctx.settings.disabled_features)
    want_outlook = not {"mail", "calendar", "people"} <= disabled
    want_teams = "teams" not in disabled
    if not no_sso and ctx.browser.needs_sso_extension():
        ctx.browser.open_sso_install()
        typer.echo("Optional: click 'Add to Chrome' for passwordless Windows SSO.")
        typer.prompt("Press Enter to continue to sign in", default="", show_default=False)
    if want_outlook and want_teams and not ctx.is_fake:
        from m365_cli.backends.outlook_web.session import OUTLOOK_URL
        from m365_cli.backends.teams.session import TEAMS_URL

        ctx.browser.ensure_open(OUTLOOK_URL, TEAMS_URL, minimize=False)
    if want_outlook:
        state = ctx.outlook_web.login(
            on_prompt=lambda: typer.echo("Sign in with your work account in the browser window...")
        )
        me = state.get("me") or {}
        typer.echo(f"Outlook ready: {me.get('name', '')} <{me.get('upn', '')}>".strip())
    if want_teams:
        state = ctx.teams.login(
            on_prompt=lambda: typer.echo("Waiting for Teams sign-in in the browser window...")
        )
        me = state.get("me") or {}
        typer.echo(f"Teams ready: {me.get('name', '')} <{me.get('upn', '')}>".strip())
    if want_teams:
        ctx.teams.minimize()
    elif want_outlook:
        ctx.outlook_web.minimize()


def _status(ctx: AppContext) -> dict[str, Any]:
    from m365_cli.features.teams.rules import with_own_mri

    disabled = set(ctx.settings.disabled_features)
    out: dict[str, Any] = {}
    if not {"mail", "calendar", "people"} <= disabled:
        try:
            out["outlook"] = ctx.outlook_web.status()
        except M365Error as exc:
            out["outlook"] = {"error": str(exc)}
    if "teams" not in disabled:
        try:
            out["teams"] = with_own_mri(ctx.teams.status())
        except M365Error as exc:
            out["teams"] = {"error": str(exc)}
    return out


def _lazy_group(features: list[Feature]) -> type[TyperGroup]:
    """Click group that imports and builds each feature subcommand only when invoked."""
    by_name = {f.name: f for f in features if f.build_cli}

    class _Group(TyperGroup):
        def list_commands(self, ctx: Any) -> list[str]:
            return list(dict.fromkeys([*by_name, *super().list_commands(ctx)]))

        def get_command(self, ctx: Any, cmd_name: str) -> Any:
            if (cmd := super().get_command(ctx, cmd_name)) is not None:
                return cmd
            feature = by_name.get(cmd_name)
            if feature is None or feature.build_cli is None:
                return None
            built = typer.main.get_command(feature.build_cli(_context))
            built.name = feature.name
            built.help = feature.help
            self.add_command(built, name=feature.name)
            return built

        def format_commands(self, ctx: Any, formatter: Any) -> None:
            rows: list[tuple[str, str]] = [(f.name, f.help) for f in by_name.values()]
            names = self.list_commands(ctx)
            limit = formatter.width - 6 - max((len(n) for n in names), default=10)
            for name in super().list_commands(ctx):
                if name in by_name:
                    continue
                cmd = super().get_command(ctx, name)
                if cmd is not None and not cmd.hidden:
                    rows.append((name, cmd.get_short_help_str(limit)))
            if rows:
                with formatter.section("Commands"):
                    formatter.write_dl(rows)

    return _Group


def build_app() -> typer.Typer:
    """Root CLI: one lazy sub-command per enabled feature, plus the shared commands."""
    settings = Settings.load()
    app = typer.Typer(
        cls=_lazy_group(discover_features(settings)),
        help="Microsoft 365 for agents: compact, scriptable access to your own mail and calendar.",
        no_args_is_help=True,
        pretty_exceptions_enable=False,
        rich_markup_mode=None,
    )

    @app.callback()
    def main_options(
        fake_state: Annotated[
            Path | None, typer.Option("--fake-state", help="Use the fake backend with this state file.")
        ] = None,
        data_dir: Annotated[
            Path | None, typer.Option("--data-dir", help="Directory for refs and the send log.")
        ] = None,
    ) -> None:
        """Global options."""
        _RUN.overrides = {"fake_state": fake_state, "data_dir": data_dir}

    app.add_typer(_dev_app(), name="dev")

    @app.command()
    def login(
        no_sso: Annotated[
            bool, typer.Option("--no-sso", help="Skip the optional Chrome SSO extension prompt.")
        ] = False,
    ) -> None:
        """Guided browser sign-in for Outlook and Teams (and optional Chrome SSO extension)."""
        _login(_context(), no_sso=no_sso)

    @app.command()
    def status() -> None:
        """Show the browser sign-in and token state for Outlook and Teams as JSON (no token values)."""
        typer.echo(json.dumps(_status(_context()), indent=1, ensure_ascii=False))

    @app.command()
    def mcp() -> None:
        """Run the MCP server on stdio (used by Claude Code / other MCP clients)."""
        from m365_cli.mcp_server import run

        run(_context())

    @app.command()
    def log(limit: Annotated[int, typer.Option("--limit", "-n")] = 20) -> None:
        """Show the latest send actions (mail, invitations, responses, cancellations)."""
        entries = _context().audit.recent(limit)
        typer.echo("\n".join(f"{e.at} {e.action:12} {e.summary}" for e in entries) or "(no send actions)")

    @app.command()
    def features() -> None:
        """List enabled features."""
        for f in discover_features(_context().settings):
            typer.echo(f"{f.name:10} {f.help}")

    @app.command()
    def version() -> None:
        """Print the version."""
        from m365_cli import __version__

        typer.echo(__version__)

    @app.command()
    def update() -> None:
        """Update a wheel install to the latest GitHub release."""
        from m365_cli.core.update import self_update

        self_update(typer.echo)

    return app


def main() -> None:
    """Entry point: run the CLI; expected errors are printed as one line with exit code 1."""
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(encoding="utf-8")
    try:
        build_app()()
    except M365Error as exc:
        typer.echo(f"Error: {exc}", err=True)
        raise SystemExit(1) from None
    finally:
        if _RUN.context is not None:
            _RUN.context.close()
            _RUN.context = None
