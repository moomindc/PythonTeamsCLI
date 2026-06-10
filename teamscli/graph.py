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
        "createdDateTime": m.get("composetime") or m.get("originalarrivaltime", ""),
        "from": {"user": {"displayName": sender}},
        "body": {"content": m.get("content", "")},
    }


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
            name = tp.get("spaceThreadTopic") or tp.get("topic") or c["id"][:20]
            chans.append({
                "id": c["id"],
                "displayName": name,
                "channelType": tp.get("threadType"),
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
            name = tp.get("spaceThreadTopic") or tp.get("topic") or c["id"][:20]
            chans.append({
                "id": c["id"],
                "displayName": name,
                "teamId": group_id,
                "teamName": teams.get(group_id, group_id),
                "channelType": tp.get("threadType"),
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

    def channel_messages(self, team_id: str, channel_id: str, limit: int = 20) -> list:
        data = self._get(
            f"{self._msg_host}/v1/users/ME/conversations/{channel_id}/messages",
            params={"pageSize": limit},
        )
        msgs = data.get("messages") or data.get("value", [])
        return [_normalize_message(m) for m in reversed(msgs[-limit:])]

    def send_channel_message(self, team_id: str, channel_id: str, text: str) -> dict:
        return self._post(
            f"{self._msg_host}/v1/users/ME/conversations/{channel_id}/messages",
            {"content": text, "contenttype": "text"},
        )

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
        data = self._get(
            f"{self._msg_host}/v1/users/ME/conversations/{chat_id}/messages",
            params={"pageSize": limit},
        )
        msgs = data.get("messages", [])
        return [_normalize_message(m) for m in reversed(msgs[-limit:])]

    def send_chat_message(self, chat_id: str, text: str) -> dict:
        return self._post(
            f"{self._msg_host}/v1/users/ME/conversations/{chat_id}/messages",
            {"content": text, "contenttype": "text"},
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
