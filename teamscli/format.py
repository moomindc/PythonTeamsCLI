"""Markdown-lite -> Teams HTML formatting, and @mention resolution.

Teams messages accept `contenttype: "html"` bodies with a top-level `mentions`
array (see TEAMS_API_SPEC.md §7 note and §6 `messagetype: RichText/Html`).
This module converts a small, chat-friendly markdown dialect plus `@name`
tokens into that shape. Plain messages with no markup/mentions are left
untouched and sent as `contenttype: "text"`, matching prior behaviour.

Syntax:
    **bold**   __underline__   *italic*   ~~strikethrough~~   `code`
    @name      resolved via a caller-supplied lookup callback
"""
import html
import re

_CODE_RE = re.compile(r"`(.+?)`", re.DOTALL)
_BOLD_RE = re.compile(r"\*\*(.+?)\*\*", re.DOTALL)
_UNDERLINE_RE = re.compile(r"__(.+?)__", re.DOTALL)
_STRIKE_RE = re.compile(r"~~(.+?)~~", re.DOTALL)
_ITALIC_RE = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", re.DOTALL)

# `@name` — the name token is a single run of word/./'/- characters (no spaces),
# e.g. "@alice" or "@alice.smith". Must not be preceded by a non-space character
# so email-like text ("foo@bar") isn't treated as a mention.
MENTION_RE = re.compile(r"(?<!\S)@(\w[\w.'-]*)")

_PLACEHOLDER = "\x00MENTION{}\x00"


def extract_mentions(text: str) -> list:
    """Return the distinct @tokens (without the @) referenced in text, first-seen order."""
    seen = []
    for m in MENTION_RE.finditer(text):
        name = m.group(1)
        if name not in seen:
            seen.append(name)
    return seen


def format_message(text: str, mention_resolver=None):
    """Convert markdown-lite + @mentions into a Teams message body.

    mention_resolver: optional callable(name_token) -> {"mri", "displayName"} or None.
        Called once per distinct @token found. Unresolved tokens are left as literal text.

    Returns (content, contenttype, messagetype, mentions) ready to pass to
    GraphClient.send_channel_message / send_chat_message.
    """
    mentions = []
    placeholders = {}
    working = text

    if mention_resolver:
        def _sub_mention(m):
            token = m.group(1)
            resolved = mention_resolver(token)
            if not resolved:
                return m.group(0)
            idx = len(mentions)
            mentions.append({
                "mentionType": "person",
                "mri": resolved["mri"],
                "mentionId": idx,
                "displayName": resolved["displayName"],
            })
            key = _PLACEHOLDER.format(idx)
            placeholders[key] = f'<at id="{idx}">{html.escape(resolved["displayName"])}</at>'
            return key

        working = MENTION_RE.sub(_sub_mention, working)

    escaped = html.escape(working, quote=False)

    escaped, n_code = _CODE_RE.subn(lambda m: f"<code>{m.group(1)}</code>", escaped)
    escaped, n_bold = _BOLD_RE.subn(lambda m: f"<b>{m.group(1)}</b>", escaped)
    escaped, n_under = _UNDERLINE_RE.subn(lambda m: f"<u>{m.group(1)}</u>", escaped)
    escaped, n_strike = _STRIKE_RE.subn(lambda m: f"<s>{m.group(1)}</s>", escaped)
    escaped, n_italic = _ITALIC_RE.subn(lambda m: f"<i>{m.group(1)}</i>", escaped)

    for key, frag in placeholders.items():
        escaped = escaped.replace(key, frag)

    formatted = bool(n_code or n_bold or n_under or n_strike or n_italic or mentions)
    if not formatted:
        return text, "text", "Text", []

    return escaped, "html", "RichText/Html", mentions
