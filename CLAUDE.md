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
python main.py channels send <team> <channel> "<text>"
```

- `channels list` with no argument shows every channel (standard + sub-channels) the user is in, grouped by team.
- `<team>` and `<channel>` both accept partial display names (case-insensitive) or full IDs.
- `--limit` / `-n` sets the number of messages to fetch (default: 20).
- Messages are displayed oldest-first in a table: time | sender | body.
- Sub-channels appear with type `topic`; standard channels appear as `space`.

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

---

## Project Layout

| File | Purpose |
|---|---|
| `main.py` | Entry point — calls `cli()` |
| `teamscli/auth.py` | MSAL device-code flow, token cache (`~/.teamscli/token_cache.bin`) |
| `teamscli/graph.py` | `GraphClient` class — all Graph REST calls using `requests` |
| `teamscli/display.py` | `rich`-formatted output (tables, HTML stripping) |
| `teamscli/cli.py` | `click` command groups and argument wiring |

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
