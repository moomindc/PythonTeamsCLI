import re
import html
from datetime import datetime, timezone
from rich.console import Console
from rich.table import Table
from rich import box

console = Console()


def _strip_html(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def _fmt_time(iso: str) -> str:
    try:
        dt = datetime.fromisoformat(iso.replace("Z", "+00:00"))
        local = dt.astimezone()
        return local.strftime("%m/%d %H:%M")
    except Exception:
        return iso[:16]


def render_teams(teams: list):
    t = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    t.add_column("Team", style="bold cyan")
    t.add_column("ID", style="dim")
    for team in teams:
        t.add_row(team["displayName"], team["id"])
    console.print(t)


def _privacy_str(ch: dict) -> str:
    privacy = ch.get("privacy", "standard")
    if privacy == "private":
        return "[yellow]Private[/yellow]"
    if privacy == "shared":
        return "[yellow]Shared[/yellow]"
    return "[dim]No[/dim]"


def render_channels(channels: list):
    t = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    t.add_column("Channel", style="bold cyan")
    t.add_column("Type", style="dim", width=8)
    t.add_column("Private", width=8)
    t.add_column("ID", style="dim")
    for ch in channels:
        t.add_row(ch["displayName"], ch.get("channelType", ""), _privacy_str(ch), ch["id"])
    console.print(t)


def render_all_channels(channels: list):
    t = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    t.add_column("Team", style="bold magenta", no_wrap=True)
    t.add_column("Channel", style="bold cyan")
    t.add_column("Type", style="dim", width=8)
    t.add_column("Private", width=8)
    t.add_column("ID", style="dim")
    for ch in channels:
        t.add_row(ch["teamName"], ch["displayName"], ch.get("channelType", ""),
                   _privacy_str(ch), ch["id"])
    console.print(t)


def render_messages(messages: list):
    if not messages:
        console.print("[dim]No messages.[/dim]")
        return
    t = Table(box=box.SIMPLE, show_header=True, show_lines=True, header_style="bold")
    t.add_column("Time", style="dim", width=12, no_wrap=True)
    t.add_column("From", style="bold yellow", width=22, no_wrap=True)
    t.add_column("Message")
    t.add_column("ID", style="dim", width=16, no_wrap=True)
    for msg in messages:
        sender = (
            ((msg.get("from") or {}).get("user") or {}).get("displayName")
            or "System"
        )
        body = _strip_html((msg.get("body") or {}).get("content", ""))
        time = _fmt_time(msg.get("createdDateTime", ""))
        t.add_row(time, sender, body, msg.get("id", ""))
    console.print(t)


def render_activity(items: list, hours: int = 24):
    if not items:
        console.print(f"[dim]No activity in the last {hours} hour(s).[/dim]")
        return
    t = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    t.add_column("Type", style="dim", width=8)
    t.add_column("Team", style="bold magenta", no_wrap=True)
    t.add_column("Name", style="bold cyan")
    t.add_column("Unread", width=7)
    t.add_column("Last Activity", style="dim", width=12, no_wrap=True)
    t.add_column("ID", style="dim")
    for item in items:
        if item["hasUnread"] is True:
            unread_str = "[green]Yes[/green]"
        elif item["hasUnread"] is False:
            unread_str = "[dim]No[/dim]"
        else:
            unread_str = "[dim]?[/dim]"
        t.add_row(
            item["type"],
            item.get("team", ""),
            item["name"],
            unread_str,
            _fmt_time(item["lastMessageTime"]),
            item["id"],
        )
    console.print(t)


def render_chats(chats: list, me_id: str = ""):
    t = Table(box=box.SIMPLE, show_header=True, header_style="bold")
    t.add_column("Name", style="bold cyan")
    t.add_column("Type", style="dim", width=12)
    t.add_column("ID", style="dim")
    for chat in chats:
        members = chat.get("members") or []
        other_names = [
            m.get("displayName", "?")
            for m in members
            if m.get("userId") != me_id
        ]
        name = (
            ", ".join(other_names)
            or chat.get("topic")
            or "(no topic)"
        )
        t.add_row(name, chat.get("chatType", "?"), chat["id"])
    console.print(t)
