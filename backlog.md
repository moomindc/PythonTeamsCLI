# Backlog

## Unverified since last live test

These three features (added to close the "what can this CLI not do vs Teams desktop"
gap) rely on internal API conventions that aren't documented anywhere and were
implemented by inference from the rest of this reverse-engineered API, not from a
live call. They need to be exercised against a real tenant and adjusted if the
server disagrees:

- **Threaded replies** (`--reply-to` on `channels send` / `messages send`) — targets
  `POST .../conversations/{channelId};messageid={parentId}/messages`. The
  `;messageid=` suffix convention is inferred from how Skype/Teams subthreads are
  addressed elsewhere in this API family; it has not been confirmed against a live
  send. If it 404s or silently posts as a new top-level message, the addressing
  scheme needs correcting.

- **@mentions** — sends `contenttype: html` with `<at id="N">Name</at>` in the body
  and a top-level `mentions: [{mentionType, mri, mentionId, displayName}]` array.
  This shape matches the general Teams/Skype mention convention, but the exact
  field names (`mri` vs `id`, `mentionId` vs `id`) are unconfirmed. Resolution
  itself is also a workaround: there's no roster/people-search endpoint in this
  API, so `resolve_member()` in `graph.py` scans up to 200 recent messages in the
  conversation and matches by sender display name — someone who hasn't posted
  recently can't be mentioned.

- **Private/shared channel detection** (`Private` column in `channels list`) —
  `_channel_privacy()` in `graph.py` checks several plausible field names
  (`privacy`, `membershipType`, `isPrivate`) across `threadProperties` and
  `properties`, since none is documented for this API the way Graph's
  `channel.membershipType` is. If none of those fields are actually present on
  private channels in this tenant, every channel will show as "No" regardless of
  its real privacy setting.

Rich text formatting (`**bold**` etc., `contenttype: html`) is lower-risk — the
`contenttype: html` / `messagetype: RichText/Html` shape is already confirmed by
the "Send a Message" section of TEAMS_API_SPEC.md and by inbound messages, which
are frequently `RichText/Html` already.

---

## Known issues / outstanding

- **`chats list` shows no member names** — `graph.py:chats()` always returns `members: []`. The display function falls back to topic or `(no topic)`, making it hard to identify who a conversation is with. The conversations endpoint doesn't include participant names; a separate call per chat would be needed to resolve them.

- **Current user can't be identified** — `graph.py:me()` is a stub returning `{"id": ""}`. The `render_chats` function uses `me_id` to filter you out of the members list, but it never works. A real `/v1/users/ME/profile` call or equivalent is needed.

- **Conversation list capped at 200 with no pagination** — `_all_conversations()` fetches `pageSize=200` in one shot. Users with more than 200 combined chats and channels get silently truncated results. Needs a pagination loop following `nextLink` or equivalent cursor.

- **Team display names can fall back to raw GUIDs** — `joined_teams()` tries several fields (`spaceName`, `teamName`, `name`, `spaceThreadTopic`) and falls back to the `groupId` GUID if none are present. Some teams may appear as long UUIDs in the list.

- **CLAUDE.md permissions table is stale** — It lists Graph API scopes (`Team.ReadBasic.All`, `ChannelMessage.Read.All`, etc.) that the code never requests. The actual scope is `api.spaces.skype.com/.default`.

- **No Skype token caching** — `get_tokens()` re-exchanges the AAD token for a Skype token on every command invocation, adding ~300–500 ms of latency. The Skype token could be persisted alongside the MSAL cache.

---

## Ideas for improvement

### Usability

- **`--json` output flag** — Machine-readable output for scripting (pipe into `jq`, use in shell scripts). Add to all list/history commands.

- **`chats list` as a table** — Currently uses `console.print` in a loop; inconsistent with `teams list` and `channels list` which use `rich.Table`. Unify the formatting.

- **`--since <date>` filter** — Filter messages newer than a given date/time instead of using a raw count limit.

- **`messages list --watch`** — Poll for new messages every N seconds and print them as they arrive, like `tail -f`.

- **`--version` flag** — Print the CLI version and exit.

### Functionality

- **Message search** — `messages search <team> <channel> "<query>"` or `chats search <chat-id> "<query>"`.

- **Unread counts** — Show how many unread messages are in each chat/channel in the list views.

- **Resolve chat participants** — Fetch member display names for `chats list` so conversations show as "Alice, Bob" instead of a bare ID.

- **Attachment/file indicators** — Currently attachment content is stripped silently. At minimum, show a `[attachment: filename.pdf]` placeholder in the message body.

### Reliability / internals

- **Paginate conversations** — Follow `syncState` or `nextLink` cursors in `_all_conversations()` until all results are fetched, removing the silent 200-item cap.

- **Encrypt token cache** — The MSAL cache is stored as plaintext JSON. Use `keyring` or Windows DPAPI (`win32crypt`) to encrypt it at rest.

- **Tests** — No tests exist. Add unit tests for name resolution logic (`resolve_team`, `resolve_channel`) and display formatting at minimum; add integration tests with a recorded HTTP fixture for the auth/token flow.

- **Graceful rate-limit handling** — No retry logic for HTTP 429. Add exponential backoff on rate-limited responses.
