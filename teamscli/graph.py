import requests
from datetime import datetime, timezone, timedelta
from .auth import get_tokens

_FALLBACK_MSG_HOST = "https://emea.ng.msg.teams.microsoft.com"


def _parse_teams_time(raw) -> datetime:
    """Parse Teams timestamp formats (ISO, epoch-ms/us, compound 'ts;ts;n') to UTC datetime."""
    s = str(raw).strip().split(";")[0].strip()
    if not s:
        raise ValueError("empty timestamp")
    if s.replace(".", "").isdigit():
        ts = float(s)
        if ts > 1e15:
            ts /= 1e6   # microseconds → seconds
        elif ts > 1e12:
            ts /= 1e3   # milliseconds → seconds
        # else already seconds
        return datetime.fromtimestamp(ts, tz=timezone.utc)
    return datetime.fromisoformat(s.replace("Z", "+00:00"))


def _normalize_message(m: dict) -> dict:
    """Convert Teams internal message shape to the format display.py expects."""
    sender = m.get("imdisplayname") or "System"
    return {
        "id": m.get("id") or m.get("clientmessageid", ""),
        "createdDateTime": m.get("composetime") or m.get("originalarrivaltime", ""),
        "from": {"user": {"displayName": sender}},
        "body": {"content": m.get("content", "")},
    }


def _channel_privacy(tp: dict, props: dict) -> str:
    """Best-effort privacy classification for a channel.

    The internal API does not document a privacy field the way Graph's
    `channel.membershipType` does. This checks the field names/values seen in
    Graph and in other reverse-engineered Teams clients (`privacy`,
    `membershipType`, `isPrivate`) across both threadProperties and
    properties, and falls back to "standard" (Graph's own default) if none
    are present. Treat this as a heuristic, not a guarantee.
    """
    for src in (tp, props):
        for key in ("privacy", "membershipType", "channelType"):
            val = src.get(key)
            if isinstance(val, str) and val.lower() in ("private", "shared"):
                return val.lower()
        if src.get("isPrivate") in (True, "true", "True"):
            return "private"
    return "standard"


class GraphClient:
    def __init__(self):
        _, skype_token, chat_url = get_tokens()
        self._msg_host = chat_url or _FALLBACK_MSG_HOST
        self._s = requests.Session()
        # Messaging service authenticates via the Skype token, not an OAuth Bearer token.
        # Both header forms are included for compatibility across endpoint versions.
        self._s.headers.update({
            "Authentication": f"skypetoken {skype_token}",
            "X-Skypetoken": skype_token,
            "Accept": "application/json",
            "Content-Type": "application/json",
        })
        self._convs_cache = None  # lazily loaded; shared across teams/channels/chats calls
        self._roster_cache = {}   # conversation_id -> {displayName: mri}, built lazily for @mentions

    def _get(self, url: str, params: dict = None):
        resp = self._s.get(url, params=params)
        self._check(resp)
        return resp.json()

    def _post(self, url: str, body: dict):
        resp = self._s.post(url, json=body)
        self._check(resp)
        return resp.json()

    @staticmethod
    def _check(resp):
        if resp.status_code == 401:
            raise SystemExit("Session expired. Run: python main.py auth login")
        if resp.status_code == 403:
            msg = ""
            try:
                d = resp.json()
                msg = d.get("message") or d.get("errorCode", "")
            except Exception:
                pass
            raise SystemExit(f"Access denied.\n{msg}")
        try:
            resp.raise_for_status()
        except requests.HTTPError:
            raise SystemExit(f"API error {resp.status_code}: {resp.text[:300]}")

    def _all_conversations(self, debug: bool = False) -> list:
        """Fetch all thread conversations once and cache for the session."""
        if self._convs_cache is None:
            all_convs = []
            url = f"{self._msg_host}/v1/users/ME/conversations"
            params = {"view": "msnp24Equivalent", "pageSize": 500}
            page_num = 0
            while url:
                data = self._get(url, params=params)
                page = data.get("conversations") or data.get("value") or []
                all_convs.extend(page)
                page_num += 1
                if debug:
                    top_keys = list(data.keys())
                    meta = data.get("_metadata", {})
                    print(f"[debug] page {page_num}: {len(page)} convs, top keys={top_keys}, _metadata keys={list(meta.keys())}")
                # Teams internal API paginates via nextLink or _metadata.backwardLink
                meta = data.get("_metadata", {})
                url = data.get("nextLink") or meta.get("backwardLink") or None
                params = None  # continuation URL already includes query params
            if debug:
                print(f"[debug] total conversations fetched: {len(all_convs)}")
            self._convs_cache = all_convs
        return self._convs_cache

    # ── Me ────────────────────────────────────────────────────────────────────

    def me(self) -> dict:
        # Not needed for routing with this API; return a stub so cli.py is unchanged.
        return {"id": "", "displayName": ""}

    # ── Teams ─────────────────────────────────────────────────────────────────

    def joined_teams(self) -> list:
        """Extract unique teams from channel conversations (space = General channel, topic = other channels)."""
        seen = {}
        convs = self._all_conversations()

        # First pass: space threads carry the team display name
        for c in convs:
            tp = c.get("threadProperties", {})
            if tp.get("threadType") != "space":
                continue
            group_id = tp.get("groupId", "")
            if not group_id or group_id in seen:
                continue
            top_props = c.get("properties") or {}
            display_name = (
                top_props.get("spaceName")
                or top_props.get("teamName")
                or top_props.get("name")
                or tp.get("spaceThreadTopic", "")
                or group_id
            )
            seen[group_id] = {"id": group_id, "displayName": display_name}

        # Second pass: topic threads are non-General team channels; add any team not yet seen
        for c in convs:
            tp = c.get("threadProperties", {})
            if tp.get("threadType") != "topic":
                continue
            group_id = tp.get("groupId", "")
            if not group_id or group_id in seen:
                continue
            seen[group_id] = {"id": group_id, "displayName": group_id}

        return list(seen.values())

    def resolve_team(self, name_or_id: str) -> dict:
        teams = self.joined_teams()
        for t in teams:
            if t["id"] == name_or_id:
                return t
        lower = name_or_id.lower()
        matches = [t for t in teams if lower in t["displayName"].lower()]
        if not matches:
            raise SystemExit(f"Team not found: {name_or_id!r}")
        if len(matches) > 1:
            names = ", ".join(t["displayName"] for t in matches)
            raise SystemExit(f"Ambiguous team {name_or_id!r} — matches: {names}")
        return matches[0]

    # ── Channels ──────────────────────────────────────────────────────────────

    def channels(self, team_id: str) -> list:
        """Return all channels (standard and sub-channels) for a team."""
        chans = []
        for c in self._all_conversations():
            tp = c.get("threadProperties", {})
            if tp.get("threadType") not in ("space", "topic"):
                continue
            if tp.get("groupId") != team_id:
                continue
            props = c.get("properties") or {}
            name = tp.get("spaceThreadTopic") or tp.get("topic") or c["id"][:20]
            privacy = _channel_privacy(tp, props)
            chans.append({
                "id": c["id"],
                "displayName": name,
                "channelType": tp.get("threadType"),
                "privacy": privacy,
                "private": privacy != "standard",
            })
        return chans

    def all_channels(self) -> list:
        """Return all channels the user is a member of, across all teams."""
        teams = {t["id"]: t["displayName"] for t in self.joined_teams()}
        chans = []
        for c in self._all_conversations():
            tp = c.get("threadProperties", {})
            if tp.get("threadType") not in ("space", "topic"):
                continue
            group_id = tp.get("groupId", "")
            if not group_id:
                continue
            props = c.get("properties") or {}
            name = tp.get("spaceThreadTopic") or tp.get("topic") or c["id"][:20]
            privacy = _channel_privacy(tp, props)
            chans.append({
                "id": c["id"],
                "displayName": name,
                "teamId": group_id,
                "teamName": teams.get(group_id, group_id),
                "channelType": tp.get("threadType"),
                "privacy": privacy,
                "private": privacy != "standard",
            })
        return chans

    def resolve_channel(self, team_id: str, name_or_id: str) -> dict:
        chans = self.channels(team_id)
        for c in chans:
            if c["id"] == name_or_id:
                return c
        lower = name_or_id.lower()
        matches = [c for c in chans if lower in c["displayName"].lower()]
        if not matches:
            raise SystemExit(f"Channel not found: {name_or_id!r}")
        if len(matches) > 1:
            names = ", ".join(c["displayName"] for c in matches)
            raise SystemExit(f"Ambiguous channel {name_or_id!r} — matches: {names}")
        return matches[0]

    # ── Channel messages ──────────────────────────────────────────────────────

    def _raw_messages(self, conversation_id: str, limit: int = 20) -> list:
        data = self._get(
            f"{self._msg_host}/v1/users/ME/conversations/{conversation_id}/messages",
            params={"pageSize": limit},
        )
        return data.get("messages") or data.get("value", [])

    def channel_messages(self, team_id: str, channel_id: str, limit: int = 20) -> list:
        msgs = self._raw_messages(channel_id, limit=limit)
        return [_normalize_message(m) for m in reversed(msgs[-limit:])]

    def send_channel_message(self, team_id: str, channel_id: str, text: str,
                              reply_to: str = None, contenttype: str = "text",
                              messagetype: str = None, mentions: list = None) -> dict:
        """Post a message to a channel, or reply into an existing thread.

        `reply_to` is the `id` of a top-level message in the channel (as shown
        by `channels history`). Threaded replies target
        `{channel_id};messageid={reply_to}` — this convention is not documented
        for this internal API but matches how Teams desktop addresses
        sub-threads; verify against a live tenant.
        """
        target = f"{channel_id};messageid={reply_to}" if reply_to else channel_id
        body = {"content": text, "contenttype": contenttype}
        if messagetype:
            body["messagetype"] = messagetype
        if mentions:
            body["mentions"] = mentions
        return self._post(
            f"{self._msg_host}/v1/users/ME/conversations/{target}/messages",
            body,
        )

    def resolve_member(self, conversation_id: str, name: str) -> dict:
        """Best-effort @mention resolution.

        There is no roster/people-search endpoint documented for this
        internal API, so this scans recent message senders in the
        conversation and matches by display name. A user must have posted
        recently to be resolvable this way. Returns None if there is no
        match or the match is ambiguous.
        """
        cache = self._roster_cache.get(conversation_id)
        if cache is None:
            cache = {}
            for m in self._raw_messages(conversation_id, limit=200):
                sender = m.get("imdisplayname")
                mri = m.get("from")
                if sender and mri and sender not in cache:
                    cache[sender] = mri
            self._roster_cache[conversation_id] = cache
        lower = name.lower()
        matches = [(dn, mri) for dn, mri in cache.items() if lower in dn.lower()]
        if len(matches) == 1:
            dn, mri = matches[0]
            return {"mri": mri, "displayName": dn}
        return None

    # ── Chats ─────────────────────────────────────────────────────────────────

    def chats(self) -> list:
        """Return all non-channel conversations (DMs and group chats)."""
        result = []
        for c in self._all_conversations():
            props = c.get("threadProperties", {})
            if props.get("threadType") != "space":
                result.append({
                    "id": c.get("id", ""),
                    "chatType": props.get("threadType", "chat"),
                    "topic": props.get("topic", ""),
                    "members": [],
                })
        return result

    def chat_messages(self, chat_id: str, limit: int = 20) -> list:
        msgs = self._raw_messages(chat_id, limit=limit)
        return [_normalize_message(m) for m in reversed(msgs[-limit:])]

    def send_chat_message(self, chat_id: str, text: str, contenttype: str = "text",
                           messagetype: str = None, mentions: list = None) -> dict:
        body = {"content": text, "contenttype": contenttype}
        if messagetype:
            body["messagetype"] = messagetype
        if mentions:
            body["mentions"] = mentions
        return self._post(
            f"{self._msg_host}/v1/users/ME/conversations/{chat_id}/messages",
            body,
        )

    # ── Activity summary ──────────────────────────────────────────────────────

    @staticmethod
    def _conv_last_time(c: dict):
        """Return the best available last-message timestamp raw value from a conversation object."""
        tp = c.get("threadProperties", {})
        props = c.get("properties") or {}
        # Check all known field locations in priority order
        for raw in (
            tp.get("lastMessageTimeUtc"),
            tp.get("lastDeliveredTimeUtc"),
            props.get("lastMessageTimeUtc"),
            props.get("lastDeliveredTimeUtc"),
            props.get("lastimreceivedtime"),
            # Teams internal API uses `version` as the conversation's last-modified timestamp
            # when dedicated lastMessageTimeUtc fields are absent (common in this API variant).
            tp.get("version"),
            c.get("version"),
        ):
            if raw:
                return raw
        # Fall back to the most recent inline message if the API embedded any
        inline = c.get("messages") or []
        for m0 in inline:
            if not isinstance(m0, dict):
                continue
            raw = m0.get("composetime") or m0.get("originalarrivaltime")
            if raw:
                return raw
        return None

    def recent_activity(self, hours: int = 24, debug: bool = False) -> list:
        """Return all chats and channels with a message in the last `hours` hours, newest first.

        Each entry includes a `hasUnread` field derived from `consumptionhorizon` when
        available; it is None when the API does not provide read-state metadata.
        """
        import json as _json
        cutoff = datetime.now(timezone.utc) - timedelta(hours=hours)
        teams_map = {t["id"]: t["displayName"] for t in self.joined_teams()}
        results = []

        for c in self._all_conversations():
            tp = c.get("threadProperties", {})
            props = c.get("properties") or {}

            last_time_raw = self._conv_last_time(c)

            if debug:
                name_hint = (
                    tp.get("spaceThreadTopic") or tp.get("topic")
                    or props.get("spaceName") or props.get("teamName")
                    or props.get("name") or c.get("id", "")[:30]
                )
                print(f"[debug] conv={name_hint!r}  threadType={tp.get('threadType')!r}"
                      f"  last_time_raw={last_time_raw!r}"
                      f"  tp.version={tp.get('version')!r}"
                      f"  c.version={c.get('version')!r}"
                      f"  tp_keys={list(tp.keys())}"
                      f"  props_keys={list(props.keys())}")

            if not last_time_raw:
                continue

            try:
                last_time = _parse_teams_time(last_time_raw)
            except Exception as exc:
                if debug:
                    print(f"[debug]   └─ parse failed: {exc}")
                continue

            if last_time < cutoff:
                continue

            has_unread = None
            horizon_raw = props.get("consumptionhorizon") or tp.get("consumptionhorizon")
            if horizon_raw:
                try:
                    has_unread = last_time > _parse_teams_time(horizon_raw)
                except Exception:
                    pass

            thread_type = tp.get("threadType", "")
            group_id = tp.get("groupId", "")

            if thread_type in ("space", "topic"):
                name = tp.get("spaceThreadTopic") or tp.get("topic") or c["id"][:20]
                results.append({
                    "type": "channel",
                    "name": name,
                    "team": teams_map.get(group_id, group_id),
                    "teamId": group_id,
                    "id": c["id"],
                    "lastMessageTime": last_time.isoformat(),
                    "hasUnread": has_unread,
                })
            else:
                results.append({
                    "type": "chat",
                    "name": tp.get("topic") or c["id"],
                    "team": "",
                    "teamId": "",
                    "id": c["id"],
                    "lastMessageTime": last_time.isoformat(),
                    "hasUnread": has_unread,
                })

        results.sort(key=lambda x: x["lastMessageTime"], reverse=True)
        return results
