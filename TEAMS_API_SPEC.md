# Teams Internal API — Full Specification

This document describes every API call made by TeamsCLI, the data shapes returned,
and the reasoning behind the design choices — specifically why Microsoft Graph was
not used.

---

## Table of Contents

1. [Why Not Microsoft Graph?](#1-why-not-microsoft-graph)
2. [Concepts: Teams vs Channels vs Chats](#2-concepts-teams-vs-channels-vs-chats)
3. [Authentication](#3-authentication)
4. [HTTP Transport & Headers](#4-http-transport--headers)
5. [Endpoint: List All Conversations](#5-endpoint-list-all-conversations)
6. [Endpoint: List Messages](#6-endpoint-list-messages)
7. [Endpoint: Send a Message](#7-endpoint-send-a-message)
8. [Data Model Reference](#8-data-model-reference)
9. [Timestamp Formats](#9-timestamp-formats)
10. [Error Responses](#10-error-responses)
11. [Name Resolution Layer](#11-name-resolution-layer)

---

## 1. Why Not Microsoft Graph?

Microsoft Graph (`https://graph.microsoft.com/v1.0/`) is the official, documented API
for Microsoft 365. It is the right choice for applications registered in Azure AD with
IT-admin consent. However, it cannot be used here for the following reasons:

### The admin-consent wall

The Graph permissions required for reading and sending Teams messages are:

| Permission | Type | Consent required |
|---|---|---|
| `ChannelMessage.Read.All` | Delegated | Admin |
| `ChannelMessage.ReadWrite` | Delegated | Admin |
| `Chat.Read` | Delegated | Admin (most tenants) |
| `Chat.ReadWrite` | Delegated | Admin (most tenants) |

In enterprise Microsoft 365 tenants, **admin consent is required** before any user can
grant these permissions to a third-party app. Most end-users cannot register an Azure
AD app and grant it these permissions themselves — IT must approve.

### The internal API approach

The Teams desktop and mobile clients do not use Microsoft Graph for messaging. They use
an older internal REST API rooted at regional hosts like:

```
https://emea.ng.msg.teams.microsoft.com
https://americast.ng.msg.teams.microsoft.com
```

This API predates Graph and uses **Skype tokens** for authentication rather than OAuth
Bearer tokens. It is the same API the official Teams mobile app calls.

The key insight is that the **Teams mobile app** (`client_id: 1fec8e78-bce4-4aaf-ab1b-5451cc387264`)
is a **first-party Microsoft application** that is **pre-consented in every Microsoft 365 tenant**.
Any user can authenticate as this app and receive a token scoped to `api.spaces.skype.com`
without IT admin involvement.

### Trade-offs

| | Microsoft Graph | Internal (Skype) API |
|---|---|---|
| Documentation | Full, official | None — reverse-engineered |
| Admin consent | Required for messages | Not required |
| Stability | Stable, versioned | Unofficial, may change |
| Token type | OAuth Bearer | Skype token |
| Regional routing | Single global endpoint | Per-tenant regional host |

---

## 2. Concepts: Teams vs Channels vs Chats

These three terms refer to distinct objects in Microsoft Teams. All three are ultimately
represented as **conversations** in the internal API, distinguished by a `threadType` field.

### Teams

A **Team** is an organisational grouping — a workspace shared by a set of people.
It has a display name (e.g., "Engineering") and a unique GUID (`groupId`).

A Team is not a conversation itself; it is inferred from the channels it contains.
There is no dedicated "list teams" endpoint in the internal API — teams are discovered
by scanning channel conversations and reading their `groupId`.

### Channels

A **Channel** is a threaded conversation space within a Team. Every Team has at least
one channel (General) and may have many more. Channels have two sub-types:

| `threadType` | Meaning |
|---|---|
| `space` | The General channel (the primary/default channel of a Team) |
| `topic` | Any other channel — named sub-channels, private channels, etc. |

Both `space` and `topic` threads carry a `groupId` linking them to their parent Team.
The channel display name is stored in `threadProperties.spaceThreadTopic` (for `space`)
or `threadProperties.topic` (for `topic`).

### Chats

A **Chat** is a direct message (DM) or group chat — a conversation between specific
people that is not part of any Team. The `threadType` for chats is typically absent,
`null`, or set to `"chat"`. Chats do not carry a `groupId`.

Chat IDs look like: `19:abc123def456...@thread.v2`

---

## 3. Authentication

Authentication is a two-step process. Step 1 obtains an Azure AD token. Step 2
exchanges it for a Skype token and discovers the correct regional messaging host.

### Step 1 — Azure AD Device Code Flow

**Library:** `msal` (Microsoft Authentication Library for Python)

**Client application:**

| Field | Value |
|---|---|
| `client_id` | `1fec8e78-bce4-4aaf-ab1b-5451cc387264` |
| `authority` | `https://login.microsoftonline.com/organizations` |
| `scopes` | `["https://api.spaces.skype.com/.default"]` |

The client ID is the **official Microsoft Teams mobile application**. Using `.default`
as the scope suffix requests all permissions pre-consented to that application, which
includes access to `api.spaces.skype.com` (the Skype/Teams messaging backend).

The `organizations` authority means the flow works for any work or school Microsoft
365 account, but not personal Microsoft accounts.

**Device code flow:**

1. MSAL calls `https://login.microsoftonline.com/organizations/oauth2/v2.0/devicecode` and
   returns a `user_code` (e.g., `ABCD1234`) and a verification URL
   (`https://microsoft.com/devicelogin`).
2. The user opens the URL in a browser, enters the code, and completes normal
   Microsoft 2FA (MFA).
3. MSAL polls `https://login.microsoftonline.com/organizations/oauth2/v2.0/token`
   until the user completes authentication.

**Silent refresh:** On subsequent runs, MSAL checks the local token cache. If a valid
access token exists or can be silently refreshed using the cached refresh token, no
browser interaction is needed. Refresh tokens are valid for approximately 90 days of
active use.

**Token cache:** Serialised to `~/.teamscli/token_cache.bin` (JSON text, MSAL format).

**AAD token response (relevant fields):**

```json
{
  "access_token": "<JWT — used only to obtain Skype token>",
  "token_type": "Bearer",
  "expires_in": 3600,
  "scope": "https://api.spaces.skype.com/.default",
  "refresh_token": "<long-lived>",
  "id_token": "<JWT — contains user claims>"
}
```

### Step 2 — Skype Token Exchange

The AAD access token is immediately exchanged for a **Skype token** and a **regional
chat service URL**. The AAD token is not used directly for any subsequent API call.

**Request:**

```
POST https://authsvc.teams.microsoft.com/v1.0/authz
Authorization: Bearer <aad_access_token>
Content-Type: application/json
```

No request body is required.

**Response:**

```json
{
  "tokens": {
    "skypeToken": "<opaque string — used for all subsequent API calls>",
    "expiresIn": 86400
  },
  "regionGtms": {
    "chatService":   "https://emea.ng.msg.teams.microsoft.com",
    "ams":           "https://emea.ng.ams.teams.microsoft.com",
    "calling":       "https://calling.teams.microsoft.com",
    "notification":  "https://teams.microsoft.com"
  },
  "tenantId": "<GUID>",
  "userId":   "<Skype MRI — e.g. 8:orgid:xxxxxxxx>"
}
```

**Key fields:**

| Field | Type | Description |
|---|---|---|
| `tokens.skypeToken` | string | Opaque bearer-style token. Sent as `Authentication: skypetoken {value}` and `X-Skypetoken: {value}` on every subsequent request. |
| `regionGtms.chatService` | string | The correct regional messaging host for this tenant. All message API calls go here. |

**Fallback:** If `regionGtms.chatService` is absent, the code falls back to
`https://emea.ng.msg.teams.microsoft.com`.

**Why two auth headers?** The `Authentication: skypetoken …` header is the original
format. `X-Skypetoken` is a newer/alternative header accepted by some endpoint versions.
Both are sent for maximum compatibility.

---

## 4. HTTP Transport & Headers

All API calls after authentication go to the regional messaging host using a persistent
`requests.Session`. The session has these headers set for the lifetime of the session:

```
Authentication: skypetoken <skype_token>
X-Skypetoken: <skype_token>
Accept: application/json
Content-Type: application/json
```

No OAuth `Authorization: Bearer` header is used on messaging API calls.

---

## 5. Endpoint: List All Conversations

This is the single most important endpoint. It returns every conversation thread the
authenticated user is a member of — Teams channels, direct messages, and group chats
— in one paginated list. Teams and channels are derived from this data rather than
from separate list endpoints.

### Request

```
GET {chatService}/v1/users/ME/conversations
    ?view=msnp24Equivalent
    &pageSize=500
```

| Parameter | Value | Meaning |
|---|---|---|
| `view` | `msnp24Equivalent` | Requests the full conversation metadata shape used by Teams clients (MSNP24 protocol equivalent). Without this the response may be a minimal shape. |
| `pageSize` | `500` | Maximum conversations per page. |
| `ME` | literal string | Placeholder — the API resolves this to the authenticated user from the Skype token. |

### Pagination

The API may paginate the result. The next page URL is found in:

1. `response.nextLink` — a complete URL with query params already included
2. `response._metadata.backwardLink` — same format, used in some API versions

When following a pagination link, the query parameters (`view`, `pageSize`) are
dropped — the continuation URL already encodes them.

### Response

```json
{
  "conversations": [
    { ... conversation object ... },
    { ... conversation object ... }
  ],
  "_metadata": {
    "backwardLink": "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations?syncState=xxx",
    "syncState":    "xxx"
  }
}
```

Some API versions return `value` instead of `conversations` as the array key. Both
are handled.

### Conversation Object

```json
{
  "id": "19:abc123...@thread.v2",
  "version": "1748556234000",
  "threadProperties": {
    "threadType":        "space",
    "groupId":           "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
    "spaceThreadTopic":  "General",
    "topic":             "General",
    "lastMessageTimeUtc":    "1748556234000000",
    "lastDeliveredTimeUtc":  "1748556234000000",
    "consumptionhorizon":    "1748556200000000;1748556200000000;0",
    "version":           "1748556234000"
  },
  "properties": {
    "spaceName":              "Engineering",
    "teamName":               "Engineering",
    "name":                   "Engineering",
    "lastMessageTimeUtc":     "1748556234000000",
    "lastDeliveredTimeUtc":   "1748556234000000",
    "lastimreceivedtime":     "1748556234000000",
    "consumptionhorizon":     "1748556200000000;1748556200000000;0"
  },
  "messages": []
}
```

**Conversation object fields:**

| Field | Type | Description |
|---|---|---|
| `id` | string | The thread ID. Used as the conversation identifier in all message endpoints. Format: `19:...@thread.v2` |
| `version` | string | Epoch-microsecond timestamp of the last modification. Used as a fallback last-activity indicator. |
| `threadProperties.threadType` | string | Distinguishes conversation kind. See table below. |
| `threadProperties.groupId` | string (GUID) | Parent Team ID for channel threads (`space`, `topic`). Absent for chats. |
| `threadProperties.spaceThreadTopic` | string | Display name for `space` channels (the General channel name). |
| `threadProperties.topic` | string | Display name for `topic` channels or chat group names. |
| `threadProperties.lastMessageTimeUtc` | string | Epoch-microsecond or epoch-millisecond timestamp of the last message. |
| `threadProperties.lastDeliveredTimeUtc` | string | Timestamp of the last delivered message. |
| `threadProperties.consumptionhorizon` | string | Semi-colon-separated value encoding the user's read position. See §9. |
| `threadProperties.version` | string | Same as top-level `version`; present in some API variants. |
| `properties.spaceName` | string | Team display name (present on `space` threads). |
| `properties.teamName` | string | Alias for `spaceName`. |
| `properties.name` | string | Generic name field. |
| `properties.lastMessageTimeUtc` | string | Duplicate of `threadProperties.lastMessageTimeUtc` in some API variants. |
| `properties.consumptionhorizon` | string | Duplicate of `threadProperties.consumptionhorizon` in some API variants. |

**`threadType` values:**

| `threadType` | Meaning |
|---|---|
| `space` | The General (primary) channel of a Team. Carries `groupId` and `spaceName`/`teamName` in `properties`. |
| `topic` | Any non-General Team channel. Carries `groupId`. Display name is in `threadProperties.topic`. |
| `chat` | A direct message (1:1 DM). |
| `meeting` | A meeting chat. Treated as a chat in this implementation. |
| *(absent/null)* | Also treated as a chat. Older API responses may omit the field. |

---

## 6. Endpoint: List Messages

Fetches recent messages from any conversation — a channel or a chat.
The same endpoint pattern is used for both; the conversation `id` is the only difference.

### Request

```
GET {chatService}/v1/users/ME/conversations/{conversationId}/messages
    ?pageSize={limit}
```

| Parameter | Value | Description |
|---|---|---|
| `conversationId` | string | The `id` from the conversation object (e.g. `19:abc...@thread.v2`). |
| `pageSize` | integer | Number of messages to fetch. Default: 20. |

### Response

```json
{
  "messages": [
    { ... message object ... },
    { ... message object ... }
  ]
}
```

Some API versions return `value` instead of `messages`. Both are handled.

Messages are returned **newest-first** by the API. The client reverses the last
`limit` items so they are displayed oldest-first in the terminal.

### Message Object (raw from API)

```json
{
  "id":                    "1748556234123456",
  "clientmessageid":       "1748556234123456",
  "composetime":           "2024-06-10T14:30:00.000Z",
  "originalarrivaltime":   "2024-06-10T14:30:00.000Z",
  "imdisplayname":         "Alice Smith",
  "messagetype":           "RichText/Html",
  "contenttype":           "text",
  "content":               "Hello, this is a <b>message</b>.",
  "from":                  "8:orgid:xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
  "version":               "1748556234123456"
}
```

**Raw message fields:**

| Field | Type | Description |
|---|---|---|
| `id` | string | Unique message ID (epoch-microseconds as string). |
| `clientmessageid` | string | Client-assigned ID, may equal `id`. |
| `composetime` | string | ISO 8601 UTC timestamp of when the message was composed. Primary time field. |
| `originalarrivaltime` | string | ISO 8601 UTC timestamp of server receipt. Fallback to `composetime`. |
| `imdisplayname` | string | Display name of the sender. Preferred over parsing `from`. |
| `messagetype` | string | Content encoding: `RichText/Html` (HTML body), `Text` (plain text), `ThreadActivity/*` (system events). |
| `contenttype` | string | Usually `text`. |
| `content` | string | The message body. May contain HTML markup even when `messagetype` is `Text`. |
| `from` | string | Sender Skype MRI: `8:orgid:<AAD user GUID>`. Not used — `imdisplayname` is used instead. |
| `version` | string | Epoch-microsecond last-modified stamp for the message. |

### Normalised Message Object (internal format)

The raw message is normalised by `_normalize_message()` in `graph.py` into a shape
compatible with the display layer:

```json
{
  "id": "1748556234123456",
  "createdDateTime": "2024-06-10T14:30:00.000Z",
  "from": {
    "user": {
      "displayName": "Alice Smith"
    }
  },
  "body": {
    "content": "Hello, this is a <b>message</b>."
  }
}
```

This shape mirrors the Microsoft Graph `chatMessage` resource, making it possible to
switch to Graph later without changing `display.py`. `id` is carried through
unchanged from the raw message's `id`/`clientmessageid` so it can be passed to
`--reply-to` (§7).

HTML in `body.content` is stripped by `display.py` using a regex before rendering.

---

## 7. Endpoint: Send a Message

Sending to a channel and sending to a chat use the **identical endpoint pattern**
and the **identical request body**. Only the `conversationId` differs.

### Request — plain text

```
POST {chatService}/v1/users/ME/conversations/{conversationId}/messages
Content-Type: application/json

{
  "content":     "Hello from TeamsCLI",
  "contenttype": "text"
}
```

| Body field | Type | Description |
|---|---|---|
| `content` | string | The message text. |
| `contenttype` | string | `"text"` for plain messages, `"html"` for rich formatting/mentions (see below). |

### Request — rich text and @mentions

`teamscli/format.py` builds this shape whenever the outgoing text contains
markdown-lite formatting (`**bold**`, `*italic*`, `__underline__`, `~~strike~~`,
`` `code` ``) or a resolvable `@name` token:

```json
{
  "content": "hi <at id=\"0\">Alice Smith</at> can you <b>check</b> this?",
  "contenttype": "html",
  "messagetype": "RichText/Html",
  "mentions": [
    {
      "mentionType": "person",
      "mri": "8:orgid:xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
      "mentionId": 0,
      "displayName": "Alice Smith"
    }
  ]
}
```

`contenttype: html` and `messagetype: RichText/Html` are confirmed by inbound
messages, which are frequently returned in this shape (§6). The `mentions` array
shape (`mentionType`/`mri`/`mentionId`/`displayName`) follows the general
Teams/Skype mention convention but has **not been confirmed against a live send**
— verify the field names against a real response if mentions render incorrectly.

Since there is no roster/people-search endpoint documented for this API,
`GraphClient.resolve_member()` resolves an `@name` token to an `mri` by scanning
up to 200 recent messages in the target conversation and matching the sender's
`imdisplayname`; the raw `from` field of a matching message (format
`8:orgid:<AAD user GUID>`, see §6) is used directly as the `mri`.

### Request — threaded reply

```
POST {chatService}/v1/users/ME/conversations/{channelId};messageid={parentMessageId}/messages
```

Appending `;messageid={parentMessageId}` to the channel's conversation ID targets
a reply into that message's thread instead of starting a new top-level post. The
`parentMessageId` is the `id` field of an existing message (returned by the list
endpoint in §6, and now included in `channels history` / `messages list` output).
**This addressing convention is inferred, not confirmed** — it has not been
exercised against a live tenant. Only channel threads support this; 1:1/group
chats are not threaded in Teams and have no reply-to equivalent.

### Response

```json
{
  "id":              "1748556300000000",
  "clientmessageid": "1748556300000000",
  "composetime":     "2024-06-10T14:35:00.000Z"
}
```

The response echoes the server-assigned message ID and timestamp. The client does not
use these fields; it simply checks for HTTP 2xx and prints a success indicator.

---

## 8. Data Model Reference

### Team (derived)

Teams are not returned directly by any endpoint. They are inferred from channel
conversations during the `joined_teams()` call by scanning `threadProperties.groupId`.

```json
{
  "id":          "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
  "displayName": "Engineering"
}
```

| Field | Source |
|---|---|
| `id` | `threadProperties.groupId` from any `space` or `topic` conversation |
| `displayName` | `properties.spaceName` or `properties.teamName` or `properties.name` or `threadProperties.spaceThreadTopic` — whichever is first non-empty |

### Channel

```json
{
  "id":          "19:abc123...@thread.v2",
  "displayName": "General",
  "channelType": "space",
  "privacy":     "standard",
  "private":     false
}
```

| Field | Source |
|---|---|
| `id` | `conversation.id` |
| `displayName` | `threadProperties.spaceThreadTopic` (for `space`) or `threadProperties.topic` (for `topic`) |
| `channelType` | `threadProperties.threadType` — either `"space"` or `"topic"` |
| `privacy` | `"standard"` / `"private"` / `"shared"`, from `_channel_privacy()` in `graph.py`. **Heuristic and unconfirmed** — checks `privacy`/`membershipType`/`isPrivate` across `threadProperties` and `properties` since no such field is documented for this API; defaults to `"standard"` if none are present. |
| `private` | `privacy != "standard"` |

### Chat

```json
{
  "id":       "19:xyz789...@thread.v2",
  "chatType": "chat",
  "topic":    "Project Alpha",
  "members":  []
}
```

| Field | Source |
|---|---|
| `id` | `conversation.id` |
| `chatType` | `threadProperties.threadType` or `"chat"` if absent |
| `topic` | `threadProperties.topic` (may be empty for 1:1 DMs) |
| `members` | Always empty `[]` — member list is not fetched in this implementation |

### Activity Entry

Returned by `recent_activity()`. Covers both channels and chats in a unified shape.

```json
{
  "type":            "channel",
  "name":            "General",
  "team":            "Engineering",
  "teamId":          "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
  "id":              "19:abc123...@thread.v2",
  "lastMessageTime": "2024-06-10T14:30:00+00:00",
  "hasUnread":       true
}
```

| Field | Type | Description |
|---|---|---|
| `type` | string | `"channel"` for Teams channels; `"chat"` for DMs/group chats |
| `name` | string | Channel or chat display name |
| `team` | string | Parent team name (empty for chats) |
| `teamId` | string | Parent team GUID (empty for chats) |
| `id` | string | Conversation thread ID |
| `lastMessageTime` | string | ISO 8601 UTC — best available last-message timestamp |
| `hasUnread` | boolean or null | `true`/`false` if `consumptionhorizon` data is available; `null` if not |

---

## 9. Timestamp Formats

The internal API uses several inconsistent timestamp formats across different fields
and API versions. The `_parse_teams_time()` function in `graph.py` handles all of them.

| Format | Example | Notes |
|---|---|---|
| ISO 8601 UTC | `2024-06-10T14:30:00.000Z` | Standard. Used in `composetime`, `originalarrivaltime`. |
| ISO 8601 with offset | `2024-06-10T14:30:00+00:00` | Variant. |
| Epoch microseconds | `1748556234123456` | 16-digit integer-as-string. Used in `threadProperties.lastMessageTimeUtc`. |
| Epoch milliseconds | `1748556234123` | 13-digit integer-as-string. Less common. |
| Epoch seconds | `1748556234` | 10-digit. Rare. |
| Compound | `1748556234123456;1748556200000000;0` | Semicolon-separated. The first segment is the relevant timestamp. Used in `consumptionhorizon`. |

The parser strips everything after the first `;`, then distinguishes epoch from ISO by
checking if the string is all digits. Epoch values are classified by magnitude:
> 1e15 → microseconds, > 1e12 → milliseconds, else seconds.

### `consumptionhorizon` (read-state)

The `consumptionhorizon` field encodes the user's read position in a conversation.
Format: `<readUpToTimestamp>;<deliveredUpToTimestamp>;<count>` (all epoch-microseconds).

The `hasUnread` flag is computed by comparing `lastMessageTime > consumptionhorizon[0]`.
If `consumptionhorizon` is absent, `hasUnread` is `null`.

---

## 10. Error Responses

### HTTP 401 — Unauthorised

The Skype token has expired. The application exits with:
```
Session expired. Run: python main.py auth login
```

### HTTP 403 — Forbidden

The token is valid but the tenant or the specific resource has denied access.
The application exits with the `message` or `errorCode` field from the response body.

### Other HTTP errors

The application exits with `API error {status}: {body[:300]}`.

---

## 11. Name Resolution Layer

Team and channel arguments in CLI commands accept partial, case-insensitive substrings.
This is handled entirely client-side, after fetching the full conversation list.

**Algorithm:**

1. Exact match on `id` (GUID) — returns immediately without substring search.
2. Case-insensitive substring match on `displayName`.
3. If zero matches → `SystemExit("Team not found: ...")`.
4. If more than one match → `SystemExit("Ambiguous team/channel ... — matches: ...")`.
5. If exactly one match → return it.

This means `"eng"` matches `"Engineering"`, `"gen"` matches `"General"`, and `"a"`
would fail if multiple teams contain the letter "a".

---

## Appendix: Endpoint Summary

| Method | URL | Purpose |
|---|---|---|
| `POST` | `https://authsvc.teams.microsoft.com/v1.0/authz` | Exchange AAD token for Skype token + regional host |
| `GET` | `{chatService}/v1/users/ME/conversations` | List all conversations (paginated) |
| `GET` | `{chatService}/v1/users/ME/conversations/{id}/messages` | Fetch messages from a channel or chat |
| `POST` | `{chatService}/v1/users/ME/conversations/{id}/messages` | Send a message to a channel or chat |

`{chatService}` is the value of `regionGtms.chatService` from the auth response,
e.g. `https://emea.ng.msg.teams.microsoft.com`.
