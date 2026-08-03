# TeamsCLI

A Python command-line tool for reading and sending Microsoft Teams messages from the terminal.

---

## Requirements

- Python 3.10+
- A Microsoft 365 / Teams work account

No Azure app registration needed — authentication uses the Teams mobile app client, which is pre-approved in all Microsoft 365 tenants.

---

## Installation

It's recommended to install dependencies into a virtual environment (venv) rather than your system Python.

**1. Create the virtual environment** (run from the `TeamsCLI` directory):

```powershell
python -m venv venv
```

**2. Activate it:**

Windows (PowerShell):
```powershell
.\venv\Scripts\Activate.ps1
```

Windows (cmd.exe):
```cmd
.\venv\Scripts\activate.bat
```

macOS / Linux (bash/zsh):
```bash
source venv/bin/activate
```

Your prompt will change to show `(venv)` when active.

> **PowerShell execution policy error?** If `Activate.ps1` is blocked, run this once then retry:
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
> ```

**3. Install dependencies:**

```powershell
pip install -r requirements.txt
```

**4. Deactivate when done** (from any shell):

```
deactivate
```

Next time, just re-run the activate command from step 2 — no need to recreate the venv.

See [`venv.md`](venv.md) for the full walkthrough.

---

## First-time login

```powershell
python main.py auth login
```

This prints a short code and a URL (`https://microsoft.com/devicelogin`). Open the URL in any browser, enter the code, and complete your normal Microsoft 2FA login. The session is cached in `~/.teamscli/token_cache.bin` and refreshes automatically — you typically only need to do this once every 90 days.

---

## Commands

### Authentication

| Command | Description |
|---|---|
| `auth login` | Start a new device-code login session |
| `auth logout` | Clear the cached token |
| `auth status` | Check whether you are logged in |

### Teams

| Command | Description |
|---|---|
| `teams list` | List all Teams you are a member of |

### Channels

| Command | Description |
|---|---|
| `channels list` | List all channels you are a member of, across all teams |
| `channels list <team>` | List channels in a specific team |
| `channels history <team> <channel>` | Show recent messages in a channel |
| `channels send <team> <channel> "<text>" --write` | Post a message to a channel |

`--limit` / `-n` controls how many messages to fetch (default: 20).

Both standard channels (type `space`) and sub-channels (type `topic`) are shown.

### Direct & Group Chats

| Command | Description |
|---|---|
| `chats list` | List your active chats with IDs |
| `chats history <chat-id>` | Show message history for a chat |
| `chats send <chat-id> "<text>" --write` | Send a message to a chat |

`--limit` / `-n` controls how many messages to fetch (default: 20).

### Activity summary

| Command | Description |
|---|---|
| `activity` | Show all chats and channels with activity in the last 24 hours |
| `activity --hours <N>` | Use a custom look-back window (e.g. `--hours 6`) |

Results cover channels and chats together, sorted newest-first. An **Unread** column shows `Yes`/`No` when Teams provides read-state metadata, and `?` when it does not. Supports `--json`.

---

## Write protection

All commands that send or modify data require the `--write` flag. Without it the command exits with an error and nothing is sent. This prevents accidental messages from scripts or shell history re-runs.

```powershell
# Blocked — no --write
python main.py chats send 19:abc...@thread.v2 "Hello"

# Sends the message
python main.py chats send 19:abc...@thread.v2 "Hello" --write
```

---

## JSON output

Every command accepts `--json` to print machine-readable output instead of a formatted table. Read commands output the raw data array; write commands output `{"ok": true}`.

```powershell
python main.py chats list --json
python main.py channels history Engineering general --json
python main.py chats send 19:abc...@thread.v2 "Hello" --write --json
```

This is useful for piping output to `jq`, scripts, or other tools.

---

## Examples

```powershell
# See which teams you're in
python main.py teams list

# List all channels you're a member of (across all teams, including sub-channels)
python main.py channels list

# List channels in a specific team
python main.py channels list Engineering

# Read the last 30 messages in a channel
python main.py channels history Engineering general --limit 30

# Post a message to a channel
python main.py channels send Engineering general "Deploying in 5 mins" --write

# List your direct and group chats
python main.py chats list

# Read the last 50 messages in a chat (copy the ID from chats list)
python main.py chats history 19:abc123...@thread.v2 --limit 50

# Reply in a chat
python main.py chats send 19:abc123...@thread.v2 "On my way" --write

# Get chat list as JSON for a script
python main.py chats list --json | jq '.[].id'

# See everything active in the last 24 hours (channels + chats, unread flagged)
python main.py activity

# Narrow the window to 6 hours
python main.py activity --hours 6

# Pipe activity to jq to get just IDs with unread messages
python main.py activity --json | jq '.[] | select(.hasUnread == true) | .id'
```

Team and channel names accept **partial, case-insensitive matches** — typing `eng` will match `Engineering` as long as it's unambiguous.

---

## Authentication details

The tool authenticates as **you** using delegated permissions (not as an app). It uses the Teams mobile app client ID (`1fec8e78-bce4-4aaf-ab1b-5451cc387264`), which is pre-approved in all Microsoft 365 tenants. No IT involvement is required.

On login, the tool obtains an AAD access token scoped to `api.spaces.skype.com` and exchanges it for a Skype token via the Teams auth service. All subsequent API calls go directly to the regional Teams messaging endpoint (e.g. `https://emea.ng.msg.teams.microsoft.com`) using that Skype token.

Token cache is stored in `~/.teamscli/token_cache.bin`. Delete this file to force a fresh login.

---

## Project structure

```
TeamsCLI/
├── main.py              # Entry point
├── requirements.txt
├── CLAUDE.md            # LLM-readable reference for using this CLI
└── teamscli/
    ├── __init__.py
    ├── auth.py          # MSAL device-code flow, Skype token exchange, token cache
    ├── graph.py         # Teams messaging service API calls
    ├── display.py       # Rich-formatted terminal output
    └── cli.py           # Click command definitions
```

---

## Troubleshooting

**"Session expired"** — Run `python main.py auth login` again.

**403 on any command** — The Teams messaging service returned access denied. This can happen if your account doesn't have access to the team or chat, or if the token exchange failed. Try logging out and back in: `python main.py auth logout && python main.py auth login`.

**Ambiguous team/channel name** — The tool will list the matching names. Use a more specific substring or paste the full ID from `teams list` / `channels list`.
