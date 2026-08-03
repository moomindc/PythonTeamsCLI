# TeamsCLI — LLM Reference

This is a Python CLI for reading and sending Microsoft Teams messages via the Microsoft Graph API.
Entry point: `python main.py <command>`.

---

## Authentication

Before any command works, the user must be logged in.

```
python main.py auth status       # check login state
python main.py auth login        # device-code login (opens browser for 2FA)
python main.py auth logout       # clear token cache
```

Login is interactive — it prints a URL and a short code. The user opens the URL, enters the code, and completes their normal Microsoft 2FA. After that, the session is cached and silently refreshed for ~90 days.

---

## Command Reference

### Teams

```
python main.py teams list
```
Lists all Teams the user is a member of. Output includes display name and team ID.

---

### Channels

```
python main.py channels list                    # all channels across all teams
python main.py channels list <team>             # channels in a specific team
python main.py channels history <team> <channel> [--limit N]
python main.py channels send <team> <channel> "<text>" [--reply-to <id>]
```

- `channels list` with no argument shows every channel (standard + sub-channels) the user is in, grouped by team.
- `<team>` and `<channel>` both accept partial display names (case-insensitive) or full IDs.
- `--limit` / `-n` sets the number of messages to fetch (default: 20).
- Messages are displayed oldest-first in a table: time | sender | body | ID. The ID column is the message ID, used with `--reply-to`.
- Sub-channels appear with type `topic`; standard channels appear as `space`.
- `channels list` also shows a **Private** column (`Private`/`Shared`/`No`). Private/shared-channel detection is heuristic — this internal API doesn't document a privacy field the way Graph does, so treat it as best-effort.
- `--reply-to <message-id>` posts as a threaded reply into an existing message instead of starting a new top-level post. Get the message ID from `channels history`.
- Message text supports lightweight formatting and mentions — see [Rich Text & Mentions](#rich-text--mentions) below.

---

### Channel Messages (legacy commands)

```
python main.py messages list <team> <channel> [--limit N]
python main.py messages send <team> <channel> "<text>"
```

These work identically to `channels history` / `channels send` above.

---

### Chats (Direct Messages and Group Chats)

```
python main.py chats list
python main.py chats history <chat-id> [--limit N]
python main.py chats send <chat-id> "<text>"
```

- `chats list` shows all active chats with their IDs. Other chat commands need the full chat ID (copy from this output).
- Chat IDs look like: `19:abc123...@thread.v2`
- `Chat.Read` and `Chat.ReadWrite` do not require admin consent and work in all tenants.
- Message text supports lightweight formatting and mentions — see [Rich Text & Mentions](#rich-text--mentions) below. There is no `--reply-to` for chats; Teams 1:1/group chats aren't threaded the way channels are.

---

## Rich Text & Mentions

`channels send`, `messages send`, and `chats send` all accept a lightweight markdown-style syntax in `<text>`:

| Syntax | Result |
|---|---|
| `**bold**` | **bold** |
| `*italic*` | *italic* |
| `__underline__` | underline |
| `~~strike~~` | ~~strike~~ |
| `` `code` `` | `code` |
| `@name` | mention |

- A message with no formatting/mentions is sent unchanged as plain text (`contenttype: text`), matching prior behavior.
- Any formatting or mention switches the message to `contenttype: html` with the markdown converted to `<b>`/`<i>`/`<u>`/`<s>`/`<code>` tags. Plain text is HTML-escaped first so literal `<`, `>`, `&` display correctly.
- `@name` is matched case-insensitively as a substring against the display names of people who have **posted recently** in that channel/chat — there is no directory/people-search endpoint in this internal API, so someone who hasn't posted recently can't be mentioned this way. If the name doesn't match exactly one person, the CLI prints a warning and sends `@name` as literal text instead of failing the whole send.
- Implementation: `teamscli/format.py`.

---

## Name Resolution

Team and channel arguments accept **partial, case-insensitive substrings**:

- `"eng"` matches `"Engineering"`
- `"gen"` matches `"General"`
- If a partial name matches more than one item, the CLI errors and lists the matches — the user needs to be more specific.
- Full GUIDs always work and bypass name resolution.

---

## Typical Workflows

**Read recent channel messages:**
```
python main.py messages list "Engineering" "general"
```

**Post to a channel:**
```
python main.py messages send "Engineering" "general" "Deploying now"
```

**Find a direct chat and read it:**
```
python main.py chats list
python main.py chats history 19:abc...@thread.v2 --limit 30
```

**Reply in a direct chat:**
```
python main.py chats send 19:abc...@thread.v2 "Got it, thanks"
```

**Reply in a channel thread, with formatting and a mention:**
```
python main.py channels history "Engineering" "general"
python main.py channels send "Engineering" "general" "**@alice** can you take a look?" --reply-to 1748556234123456 --write
```

---

## Project Layout

| File | Purpose |
|---|---|
| `main.py` | Entry point — calls `cli()` |
| `teamscli/auth.py` | MSAL device-code flow, token cache (`~/.teamscli/token_cache.bin`) |
| `teamscli/graph.py` | `GraphClient` class — all Graph REST calls using `requests` |
| `teamscli/display.py` | `rich`-formatted output (tables, HTML stripping) |
| `teamscli/cli.py` | `click` command groups and argument wiring |
| `teamscli/format.py` | Markdown-lite → HTML formatting and @mention resolution for outgoing messages |

---

## Error Handling

| Error | Cause | Fix |
|---|---|---|
| `Session expired` | Token cache is stale | `python main.py auth login` |
| `403 Access denied` | Tenant hasn't granted `ChannelMessage.Read.All` | Use `chats` commands instead; or ask IT admin |
| `Team not found` | Partial name didn't match | Use `teams list` to find the exact name |
| `Ambiguous team/channel` | Partial name matched multiple items | Use a more specific substring or the full ID |

---

## Dependencies

- `msal` — Microsoft authentication (device code flow)
- `requests` — HTTP calls to Microsoft Graph API
- `click` — CLI framework
- `rich` — Terminal output formatting

Install: `pip install -r requirements.txt`
