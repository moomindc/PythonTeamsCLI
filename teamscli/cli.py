import sys
import json
import click
from rich.console import Console
from . import auth
from .graph import GraphClient
from . import display
from .format import format_message

console = Console()
err = Console(stderr=True, style="bold red")


def _client() -> GraphClient:
    try:
        return GraphClient()
    except SystemExit:
        raise
    except Exception as e:
        err.print(f"Error: {e}")
        sys.exit(1)


def _json_out(data):
    print(json.dumps(data, ensure_ascii=False, indent=2))


def _prepare_send(c: GraphClient, conversation_id: str, text: str):
    """Resolve @mentions and markdown-lite formatting (**bold**, *italic*,
    __underline__, ~~strike~~, `code`) into a Teams-ready message body.
    """
    unresolved = []

    def resolver(token):
        resolved = c.resolve_member(conversation_id, token)
        if not resolved:
            unresolved.append(token)
        return resolved

    content, contenttype, messagetype, mentions = format_message(text, mention_resolver=resolver)
    for token in unresolved:
        console.print(
            f"[yellow]Warning: could not resolve @{token} to a unique recent "
            f"participant — sent as literal text.[/yellow]"
        )
    return content, contenttype, messagetype, mentions


@click.group()
def cli():
    """Microsoft Teams CLI — read and send messages from the terminal."""


# ── activity ──────────────────────────────────────────────────────────────────

@cli.command("activity")
@click.option("--hours", default=24, show_default=True,
              help="Look back this many hours for recent messages.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
@click.option("--debug", is_flag=True, default=False, hidden=True,
              help="Print raw conversation metadata for every entry (diagnostic).")
def activity(hours, as_json, debug):
    """Show all chats and channels with activity in the last HOURS hours.

    Includes an Unread indicator where Teams provides read-state metadata.
    Results are sorted newest-first.
    """
    data = _client().recent_activity(hours=hours, debug=debug)
    if as_json:
        _json_out(data)
    else:
        display.render_activity(data, hours=hours)


# ── auth ──────────────────────────────────────────────────────────────────────

@cli.group(name="auth")
def auth_group():
    """Manage authentication."""


@auth_group.command("login")
def auth_login():
    """Authenticate via device code (opens browser for 2FA)."""
    auth.login()


@auth_group.command("logout")
def auth_logout():
    """Clear cached credentials."""
    auth.logout()


@auth_group.command("status")
def auth_status():
    """Show whether you are currently logged in."""
    if auth.is_logged_in():
        console.print("[green]Logged in[/green]")
    else:
        console.print("[yellow]Not logged in — run: python main.py auth login[/yellow]")


# ── teams ─────────────────────────────────────────────────────────────────────

@cli.group()
def teams():
    """List joined teams."""


@teams.command("list")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def teams_list(as_json):
    """List all teams you are a member of."""
    data = _client().joined_teams()
    if as_json:
        _json_out(data)
    else:
        display.render_teams(data)


# ── channels ──────────────────────────────────────────────────────────────────

@cli.group()
def channels():
    """List, read, and send channel messages."""


@channels.command("list")
@click.argument("team", required=False, default=None)
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def channels_list(team, as_json):
    """List channels — optionally filtered to TEAM (name or ID).

    Omit TEAM to list all channels you are a member of across all teams.
    """
    c = _client()
    if team:
        t = c.resolve_team(team)
        data = c.channels(t["id"])
    else:
        data = c.all_channels()
    if as_json:
        _json_out(data)
    elif team:
        display.render_channels(data)
    else:
        display.render_all_channels(data)


@channels.command("history")
@click.argument("team")
@click.argument("channel")
@click.option("--limit", "-n", default=20, show_default=True, help="Number of messages to fetch.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def channels_history(team, channel, limit, as_json):
    """Show recent messages in TEAM / CHANNEL."""
    c = _client()
    t = c.resolve_team(team)
    ch = c.resolve_channel(t["id"], channel)
    data = c.channel_messages(t["id"], ch["id"], limit=limit)
    if as_json:
        _json_out(data)
    else:
        display.render_messages(data)


@channels.command("send")
@click.argument("team")
@click.argument("channel")
@click.argument("text")
@click.option("--reply-to", default=None,
              help="Message ID to reply into (from 'channels history'), instead of "
                   "starting a new top-level post.")
@click.option("--write", is_flag=True, default=False, help="Required to send the message.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def channels_send(team, channel, text, reply_to, write, as_json):
    """Post TEXT to TEAM / CHANNEL. Requires --write.

    TEXT supports **bold**, *italic*, __underline__, ~~strike~~, `code`, and
    @name mentions (resolved against recent posters in the channel).
    """
    if not write:
        err.print("This command modifies data. Pass --write to confirm.")
        sys.exit(1)
    c = _client()
    t = c.resolve_team(team)
    ch = c.resolve_channel(t["id"], channel)
    content, contenttype, messagetype, mentions = _prepare_send(c, ch["id"], text)
    c.send_channel_message(t["id"], ch["id"], content, reply_to=reply_to,
                            contenttype=contenttype, messagetype=messagetype, mentions=mentions)
    if as_json:
        _json_out({"ok": True})
    else:
        console.print("[green]Sent.[/green]")


# ── messages ──────────────────────────────────────────────────────────────────

@cli.group()
def messages():
    """Read and send channel messages."""


@messages.command("list")
@click.argument("team")
@click.argument("channel")
@click.option("--limit", "-n", default=20, show_default=True, help="Number of messages to fetch.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def messages_list(team, channel, limit, as_json):
    """Show recent messages in TEAM / CHANNEL."""
    c = _client()
    t = c.resolve_team(team)
    ch = c.resolve_channel(t["id"], channel)
    data = c.channel_messages(t["id"], ch["id"], limit=limit)
    if as_json:
        _json_out(data)
    else:
        display.render_messages(data)


@messages.command("send")
@click.argument("team")
@click.argument("channel")
@click.argument("text")
@click.option("--reply-to", default=None,
              help="Message ID to reply into (from 'messages list'), instead of "
                   "starting a new top-level post.")
@click.option("--write", is_flag=True, default=False, help="Required to send the message.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def messages_send(team, channel, text, reply_to, write, as_json):
    """Post TEXT to TEAM / CHANNEL. Requires --write.

    TEXT supports **bold**, *italic*, __underline__, ~~strike~~, `code`, and
    @name mentions (resolved against recent posters in the channel).
    """
    if not write:
        err.print("This command modifies data. Pass --write to confirm.")
        sys.exit(1)
    c = _client()
    t = c.resolve_team(team)
    ch = c.resolve_channel(t["id"], channel)
    content, contenttype, messagetype, mentions = _prepare_send(c, ch["id"], text)
    c.send_channel_message(t["id"], ch["id"], content, reply_to=reply_to,
                            contenttype=contenttype, messagetype=messagetype, mentions=mentions)
    if as_json:
        _json_out({"ok": True})
    else:
        console.print("[green]Sent.[/green]")


# ── chats ─────────────────────────────────────────────────────────────────────

@cli.group()
def chats():
    """Read and send direct / group chat messages."""


@chats.command("list")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def chats_list(as_json):
    """List your active chats."""
    c = _client()
    me = c.me()
    data = c.chats()
    if as_json:
        _json_out(data)
    else:
        display.render_chats(data, me_id=me["id"])


@chats.command("history")
@click.argument("chat_id")
@click.option("--limit", "-n", default=20, show_default=True, help="Number of messages to fetch.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def chats_history(chat_id, limit, as_json):
    """Show message history for CHAT_ID (use 'chats list' to find IDs)."""
    data = _client().chat_messages(chat_id, limit=limit)
    if as_json:
        _json_out(data)
    else:
        display.render_messages(data)


@chats.command("send")
@click.argument("chat_id")
@click.argument("text")
@click.option("--write", is_flag=True, default=False, help="Required to send the message.")
@click.option("--json", "as_json", is_flag=True, default=False, help="Output as JSON.")
def chats_send(chat_id, text, write, as_json):
    """Send TEXT to CHAT_ID. Requires --write.

    TEXT supports **bold**, *italic*, __underline__, ~~strike~~, `code`, and
    @name mentions (resolved against recent participants in the chat).
    """
    if not write:
        err.print("This command modifies data. Pass --write to confirm.")
        sys.exit(1)
    c = _client()
    content, contenttype, messagetype, mentions = _prepare_send(c, chat_id, text)
    c.send_chat_message(chat_id, content, contenttype=contenttype,
                         messagetype=messagetype, mentions=mentions)
    if as_json:
        _json_out({"ok": True})
    else:
        console.print("[green]Sent.[/green]")
