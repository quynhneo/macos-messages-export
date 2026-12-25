"""Strictly read-only macOS Messages (`chat.db`) reader.

- Snapshots `chat.db` (+ `-wal`/`-shm`) to a temporary directory before reading,
  and opens SQLite in URI read-only mode (`?mode=ro`) so the live Messages app
  is never locked or modified.
- Decodes `attributedBody` for macOS Ventura (13+) messages.
- Preserves cross-boundary reactions and inline reply quotes even when date
  range filters (`--after` / `--before`) are applied.
"""

from __future__ import annotations

import os
import re
import shutil
import sqlite3
import tempfile
from datetime import datetime, timezone
from typing import Dict, List, Optional, Sequence, Set, Tuple

from .attributed_body import extract_message_text
from .contacts import (
    ContactResolver,
    looks_like_email,
    looks_like_phone,
    normalize_phone_digits,
)
from .media import resolve_attachment_path
from .models import (
    Attachment,
    ChatInfo,
    ExportData,
    Message,
    Participant,
    QuotedMessage,
    Reaction,
)

DEFAULT_CHAT_DB_PATH = os.path.expanduser("~/Library/Messages/chat.db")

# Seconds between Unix epoch (1970-01-01) and Apple Cocoa epoch (2001-01-01)
APPLE_EPOCH_OFFSET = 978307200

# macOS Messages Tapback reaction codes
TAPBACK_ADD: Dict[int, Tuple[str, str]] = {
    2000: ("❤️", "Loved"),
    2001: ("👍", "Liked"),
    2002: ("👎", "Disliked"),
    2003: ("😂", "Laughed at"),
    2004: ("‼️", "Emphasized"),
    2005: ("❓", "Questioned"),
    2006: ("😀", "Reacted"),  # Custom emoji (macOS Sequoia+), overridden by associated_message_emoji
}
TAPBACK_REMOVE_OFFSET = 1000  # 3000..3006 removes 2000..2006

_ASSOC_PART_RE = re.compile(r"^p:(\d+)/(.+)$")
_ASSOC_BP_RE = re.compile(r"^bp:(.+)$")


def apple_date_to_datetime(raw: Optional[int]) -> Optional[datetime]:
    """Convert an Apple Messages `date` value to a timezone-aware local datetime."""
    if raw is None or raw == 0:
        return None
    # Modern macOS stores nanoseconds since 2001-01-01; older macOS stored seconds
    if abs(raw) > 1_000_000_000_000:
        unix_seconds = (raw / 1_000_000_000.0) + APPLE_EPOCH_OFFSET
    else:
        unix_seconds = float(raw) + APPLE_EPOCH_OFFSET
    return datetime.fromtimestamp(unix_seconds, tz=timezone.utc).astimezone()


def datetime_to_apple_ns(dt: datetime) -> int:
    """Convert a datetime (naive assumed local, or tz-aware) to Apple nanoseconds."""
    if dt.tzinfo is None:
        dt = dt.astimezone()
    unix_seconds = dt.timestamp()
    return int((unix_seconds - APPLE_EPOCH_OFFSET) * 1_000_000_000)


def parse_associated_guid(assoc_guid: Optional[str]) -> Tuple[int, Optional[str]]:
    """Parse `associated_message_guid` into `(part_index, target_message_guid)`."""
    if not assoc_guid:
        return 0, None
    m = _ASSOC_PART_RE.match(assoc_guid)
    if m:
        return int(m.group(1)), m.group(2)
    m = _ASSOC_BP_RE.match(assoc_guid)
    if m:
        return 0, m.group(1)
    return 0, assoc_guid


class MessagesDatabase:
    """Read-only context manager around a snapshot of macOS `chat.db`."""

    def __init__(
        self,
        db_path: str = DEFAULT_CHAT_DB_PATH,
        contacts: Optional[ContactResolver] = None,
        attachments_root: Optional[str] = None,
    ) -> None:
        self.db_path = os.path.expanduser(db_path)
        self.contacts = contacts if contacts is not None else ContactResolver()
        self.attachments_root = attachments_root
        self._tmpdir: Optional[tempfile.TemporaryDirectory] = None
        self._conn: Optional[sqlite3.Connection] = None
        self._msg_cols: Set[str] = set()

    def __enter__(self) -> "MessagesDatabase":
        if not os.path.exists(self.db_path):
            raise FileNotFoundError(f"Messages database not found at: {self.db_path}")

        self._tmpdir = tempfile.TemporaryDirectory(prefix="imsg_db_")
        snap_path = os.path.join(self._tmpdir.name, "chat.db")
        try:
            shutil.copy2(self.db_path, snap_path)
            for suffix in ("-wal", "-shm"):
                sidecar = self.db_path + suffix
                if os.path.exists(sidecar):
                    try:
                        shutil.copy2(sidecar, snap_path + suffix)
                    except OSError:
                        pass
        except PermissionError as exc:
            self._cleanup()
            raise PermissionError(
                f"Permission denied reading {self.db_path}. "
                "Grant Full Disk Access to your terminal app in "
                "System Settings -> Privacy & Security -> Full Disk Access."
            ) from exc

        self._conn = sqlite3.connect(f"file:{snap_path}?mode=ro", uri=True)
        self._conn.row_factory = sqlite3.Row
        self._msg_cols = {
            row["name"]
            for row in self._conn.execute("PRAGMA table_info(message)").fetchall()
        }
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self._cleanup()

    def _cleanup(self) -> None:
        if self._conn is not None:
            try:
                self._conn.close()
            finally:
                self._conn = None
        if self._tmpdir is not None:
            try:
                self._tmpdir.cleanup()
            finally:
                self._tmpdir = None

    @property
    def conn(self) -> sqlite3.Connection:
        if self._conn is None:
            raise RuntimeError("MessagesDatabase must be used as a context manager.")
        return self._conn

    def _col(self, name: str, alias: Optional[str] = None) -> str:
        """Select column `m.<name>` if it exists on this macOS version, else NULL."""
        out_name = alias or name
        if name in self._msg_cols:
            return f"m.{name} AS {out_name}"
        return f"NULL AS {out_name}"

    def list_chats(self) -> List[ChatInfo]:
        """Return all chats with resolved participants, counts, and last activity."""
        cur = self.conn.cursor()

        # Participants per chat
        participants_by_chat: Dict[int, List[Participant]] = {}
        for row in cur.execute(
            """
            SELECT chj.chat_id, h.id AS handle_id
            FROM chat_handle_join chj
            JOIN handle h ON h.ROWID = chj.handle_id
            ORDER BY chj.chat_id, h.ROWID
            """
        ).fetchall():
            hid = row["handle_id"]
            participants_by_chat.setdefault(row["chat_id"], []).append(
                Participant(handle_id=hid, display_name=self.contacts.resolve(hid))
            )

        # Message counts and last message date per chat (excluding tapbacks)
        assoc_filter = (
            "(m.associated_message_type IS NULL OR m.associated_message_type < 2000 OR m.associated_message_type >= 4000)"
            if "associated_message_type" in self._msg_cols
            else "1=1"
        )
        stats_by_chat: Dict[int, Tuple[int, Optional[datetime]]] = {}
        for row in cur.execute(
            f"""
            SELECT cmj.chat_id, COUNT(*) AS cnt, MAX(m.date) AS last_date
            FROM chat_message_join cmj
            JOIN message m ON m.ROWID = cmj.message_id
            WHERE {assoc_filter}
            GROUP BY cmj.chat_id
            """
        ).fetchall():
            stats_by_chat[row["chat_id"]] = (
                row["cnt"],
                apple_date_to_datetime(row["last_date"]),
            )

        chats: List[ChatInfo] = []
        for row in cur.execute(
            """
            SELECT ROWID, guid, chat_identifier, display_name, service_name
            FROM chat
            """
        ).fetchall():
            cid = row["ROWID"]
            cnt, last_dt = stats_by_chat.get(cid, (0, None))
            participants = participants_by_chat.get(cid, [])
            # Fallback for 1-on-1 chats missing chat_handle_join rows
            if not participants and row["chat_identifier"]:
                ident = row["chat_identifier"]
                if not ident.startswith("chat"):
                    participants = [
                        Participant(
                            handle_id=ident,
                            display_name=self.contacts.resolve(ident),
                        )
                    ]
            chats.append(
                ChatInfo(
                    chat_id=cid,
                    guid=row["guid"] or "",
                    chat_identifier=row["chat_identifier"] or "",
                    display_name=row["display_name"] or "",
                    service_name=row["service_name"] or "",
                    participants=participants,
                    message_count=cnt,
                    last_message_date=last_dt,
                )
            )

        chats.sort(
            key=lambda c: (
                c.last_message_date.timestamp() if c.last_message_date else 0.0,
                c.message_count,
            ),
            reverse=True,
        )
        return chats

    def find_chats(self, query: str, dm_only: bool = False) -> List[ChatInfo]:
        """Find chats matching a sender name, phone number, email, or group name."""
        q = (query or "").strip()
        if not q:
            return []

        all_chats = self.list_chats()
        if dm_only:
            all_chats = [c for c in all_chats if not c.is_group]

        matches: List[ChatInfo] = []

        if looks_like_phone(q):
            q_digits = normalize_phone_digits(q)
            q_last10 = q_digits[-10:] if len(q_digits) >= 10 else q_digits
            for chat in all_chats:
                if self._chat_matches_phone(chat, q_digits, q_last10):
                    matches.append(chat)
            return matches

        if looks_like_email(q):
            q_lower = q.lower()
            for chat in all_chats:
                if any(q_lower in p.handle_id.lower() for p in chat.participants) or (
                    q_lower in chat.chat_identifier.lower()
                ):
                    matches.append(chat)
            return matches

        # Name or group title search (case-insensitive substring)
        q_lower = q.lower()
        for chat in all_chats:
            if q_lower in (chat.display_name or "").lower():
                matches.append(chat)
                continue
            if any(
                q_lower in p.display_name.lower() or q_lower in p.handle_id.lower()
                for p in chat.participants
            ):
                matches.append(chat)
        return matches

    @staticmethod
    def _chat_matches_phone(chat: ChatInfo, q_digits: str, q_last10: str) -> bool:
        candidates = [p.handle_id for p in chat.participants]
        if chat.chat_identifier:
            candidates.append(chat.chat_identifier)
        for cand in candidates:
            c_digits = normalize_phone_digits(cand)
            if not c_digits:
                continue
            if c_digits == q_digits:
                return True
            if len(q_last10) == 10 and len(c_digits) >= 10 and c_digits[-10:] == q_last10:
                return True
        return False

    def export_chats(
        self,
        chat_ids: Sequence[int],
        after: Optional[datetime] = None,
        before: Optional[datetime] = None,
        me_name: str = "Me",
        include_orphan_reactions: bool = False,
    ) -> ExportData:
        """Extract messages, inline quotes, attachments, and reactions for `chat_ids`."""
        if not chat_ids:
            raise ValueError("At least one chat_id is required.")

        all_chats = {c.chat_id: c for c in self.list_chats()}
        selected_chats = [all_chats[cid] for cid in chat_ids if cid in all_chats]
        if not selected_chats:
            raise ValueError(f"No matching chats found for IDs: {chat_ids}")

        # Unique participants across selected chats
        seen_handles: Set[str] = set()
        participants: List[Participant] = []
        for c in selected_chats:
            for p in c.participants:
                if p.handle_id not in seen_handles:
                    seen_handles.add(p.handle_id)
                    participants.append(p)

        title = (
            selected_chats[0].title
            if len(selected_chats) == 1
            else selected_chats[0].title + (
                " (Merged)"
                if len({p.display_name for p in participants}) == 1
                else f" (+{len(selected_chats) - 1} chats)"
            )
        )

        # Build date filter clauses (applied ONLY to regular messages, NOT reactions/parents)
        placeholders = ",".join("?" for _ in chat_ids)
        params: List[object] = list(chat_ids)
        date_clauses: List[str] = []
        if after is not None:
            date_clauses.append("m.date >= ?")
            params.append(datetime_to_apple_ns(after))
        if before is not None:
            date_clauses.append("m.date <= ?")
            params.append(datetime_to_apple_ns(before))

        assoc_not_tapback = (
            "(m.associated_message_type IS NULL OR m.associated_message_type < 2000 OR m.associated_message_type >= 4000)"
            if "associated_message_type" in self._msg_cols
            else "1=1"
        )
        where_parts = [f"cmj.chat_id IN ({placeholders})", assoc_not_tapback] + date_clauses
        where_sql = " AND ".join(where_parts)

        msg_select = ", ".join(
            [
                "m.ROWID AS rowid",
                "m.guid AS guid",
                "cmj.chat_id AS chat_id",
                "m.text AS text",
                self._col("attributedBody"),
                "m.is_from_me AS is_from_me",
                "m.date AS date",
                "h.id AS handle_id",
                self._col("thread_originator_guid"),
                self._col("date_edited"),
                self._col("date_retracted"),
            ]
        )

        rows = self.conn.execute(
            f"""
            SELECT {msg_select}
            FROM chat_message_join cmj
            JOIN message m ON m.ROWID = cmj.message_id
            LEFT JOIN handle h ON h.ROWID = m.handle_id
            WHERE {where_sql}
            ORDER BY m.date ASC, m.ROWID ASC
            """,
            params,
        ).fetchall()

        # Deduplicate by ROWID (in case of merged chats)
        regular_rows: List[sqlite3.Row] = []
        seen_rowids: Set[int] = set()
        for r in rows:
            if r["rowid"] not in seen_rowids:
                seen_rowids.add(r["rowid"])
                regular_rows.append(r)

        # Fetch attachments for all regular messages
        msg_rowids = [r["rowid"] for r in regular_rows]
        attachments_by_rowid = self._fetch_attachments(msg_rowids)

        # Build regular Message objects & guid index
        messages: List[Message] = []
        by_guid: Dict[str, Message] = {}
        missing_parent_guids: Set[str] = set()

        for r in regular_rows:
            is_from_me = bool(r["is_from_me"])
            handle_id = r["handle_id"] or ""
            sender_name = me_name if is_from_me else self.contacts.resolve(handle_id)
            text = extract_message_text(r["text"], r["attributedBody"])
            is_retracted = bool(r["date_retracted"])
            is_edited = bool(r["date_edited"])

            msg = Message(
                rowid=r["rowid"],
                guid=r["guid"] or "",
                chat_id=r["chat_id"],
                sender_name=sender_name,
                sender_handle=handle_id,
                is_from_me=is_from_me,
                timestamp=apple_date_to_datetime(r["date"]),
                text=text,
                attachments=attachments_by_rowid.get(r["rowid"], []),
                is_edited=is_edited,
                is_retracted=is_retracted,
            )
            messages.append(msg)
            if msg.guid:
                by_guid[msg.guid] = msg

        # Pass 2: Resolve inline reply quotes (including parent messages outside date range!)
        for r, msg in zip(regular_rows, messages):
            parent_guid = r["thread_originator_guid"]
            if parent_guid and parent_guid not in by_guid:
                missing_parent_guids.add(parent_guid)

        external_parents = self._fetch_quoted_parents(missing_parent_guids, me_name=me_name)

        for r, msg in zip(regular_rows, messages):
            parent_guid = r["thread_originator_guid"]
            if not parent_guid:
                continue
            if parent_guid in by_guid:
                parent = by_guid[parent_guid]
                msg.quoted_message = QuotedMessage(
                    guid=parent.guid,
                    sender_name=parent.sender_name,
                    timestamp=parent.timestamp,
                    text=parent.text,
                    attachment_labels=[
                        "[Photo]" if a.is_image else f"[Attachment: {a.transfer_name or 'file'}]"
                        for a in parent.attachments
                    ],
                )
            elif parent_guid in external_parents:
                msg.quoted_message = external_parents[parent_guid]
            else:
                msg.quoted_message = QuotedMessage(
                    guid=parent_guid,
                    sender_name="Unknown",
                    timestamp=None,
                    text="",
                    unavailable=True,
                )

        # Pass 3: Fetch ALL tapback reactions in these chats (cross-boundary!) and attach
        orphan_messages = self._attach_reactions(
            chat_ids=chat_ids,
            by_guid=by_guid,
            me_name=me_name,
            after=after,
            before=before,
            include_orphans=include_orphan_reactions,
        )
        if orphan_messages:
            messages.extend(orphan_messages)
            messages.sort(
                key=lambda m: (
                    m.timestamp.timestamp() if m.timestamp else 0.0,
                    m.rowid,
                )
            )

        return ExportData(
            title=title,
            chats=selected_chats,
            participants=participants,
            messages=messages,
            after=after,
            before=before,
            me_name=me_name,
        )

    def _fetch_attachments(self, msg_rowids: Sequence[int]) -> Dict[int, List[Attachment]]:
        if not msg_rowids:
            return {}
        result: Dict[int, List[Attachment]] = {}
        # Chunk to stay well under SQLite's max variable limit (999)
        chunk_size = 500
        for i in range(0, len(msg_rowids), chunk_size):
            chunk = msg_rowids[i : i + chunk_size]
            placeholders = ",".join("?" for _ in chunk)
            rows = self.conn.execute(
                f"""
                SELECT maj.message_id, a.ROWID AS attachment_id, a.guid, a.filename,
                       a.transfer_name, a.mime_type, a.uti, a.total_bytes
                FROM message_attachment_join maj
                JOIN attachment a ON a.ROWID = maj.attachment_id
                WHERE maj.message_id IN ({placeholders})
                ORDER BY maj.message_id, a.ROWID
                """,
                list(chunk),
            ).fetchall()
            for r in rows:
                mid = r["message_id"]
                att_list = result.setdefault(mid, [])
                att_list.append(
                    Attachment(
                        attachment_id=r["attachment_id"],
                        guid=r["guid"] or "",
                        filename=r["filename"],
                        resolved_path=resolve_attachment_path(
                            r["filename"], self.attachments_root
                        ),
                        transfer_name=r["transfer_name"] or "",
                        mime_type=r["mime_type"] or "",
                        uti=r["uti"] or "",
                        total_bytes=r["total_bytes"] or 0,
                        part_index=len(att_list),
                    )
                )
        return result

    def _fetch_quoted_parents(
        self, guids: Set[str], me_name: str
    ) -> Dict[str, QuotedMessage]:
        if not guids:
            return {}
        out: Dict[str, QuotedMessage] = {}
        guid_list = list(guids)
        chunk_size = 500
        for i in range(0, len(guid_list), chunk_size):
            chunk = guid_list[i : i + chunk_size]
            placeholders = ",".join("?" for _ in chunk)
            rows = self.conn.execute(
                f"""
                SELECT m.ROWID AS rowid, m.guid, m.text, {self._col("attributedBody")},
                       m.is_from_me, m.date, h.id AS handle_id
                FROM message m
                LEFT JOIN handle h ON h.ROWID = m.handle_id
                WHERE m.guid IN ({placeholders})
                """,
                chunk,
            ).fetchall()
            atts_by_rowid = self._fetch_attachments([r["rowid"] for r in rows])
            for r in rows:
                is_from_me = bool(r["is_from_me"])
                sender = me_name if is_from_me else self.contacts.resolve(r["handle_id"])
                text = extract_message_text(r["text"], r["attributedBody"])
                atts = atts_by_rowid.get(r["rowid"], [])
                out[r["guid"]] = QuotedMessage(
                    guid=r["guid"],
                    sender_name=sender,
                    timestamp=apple_date_to_datetime(r["date"]),
                    text=text,
                    attachment_labels=[
                        "[Photo]" if a.is_image else f"[Attachment: {a.transfer_name or 'file'}]"
                        for a in atts
                    ],
                )
        return out

    def _attach_reactions(
        self,
        chat_ids: Sequence[int],
        by_guid: Dict[str, Message],
        me_name: str,
        after: Optional[datetime],
        before: Optional[datetime],
        include_orphans: bool,
    ) -> List[Message]:
        if "associated_message_type" not in self._msg_cols:
            return []

        placeholders = ",".join("?" for _ in chat_ids)
        rows = self.conn.execute(
            f"""
            SELECT m.ROWID AS rowid, m.guid, cmj.chat_id, m.is_from_me, m.date,
                   h.id AS handle_id,
                   {self._col("associated_message_guid")},
                   {self._col("associated_message_type")},
                   {self._col("associated_message_emoji")}
            FROM chat_message_join cmj
            JOIN message m ON m.ROWID = cmj.message_id
            LEFT JOIN handle h ON h.ROWID = m.handle_id
            WHERE cmj.chat_id IN ({placeholders})
              AND m.associated_message_type BETWEEN 2000 AND 3999
            ORDER BY m.date ASC, m.ROWID ASC
            """,
            list(chat_ids),
        ).fetchall()

        # Replay tapbacks in chronological order per (target_guid, part_index, sender_key)
        # Active reaction map: (target_guid, part_index, sender_key) -> Reaction
        active: Dict[Tuple[str, int, str], Reaction] = {}
        orphans: List[Message] = []

        for r in rows:
            atype = r["associated_message_type"]
            part_idx, target_guid = parse_associated_guid(r["associated_message_guid"])
            if not target_guid:
                continue

            is_from_me = bool(r["is_from_me"])
            handle_id = r["handle_id"] or ""
            sender_key = "__ME__" if is_from_me else handle_id.lower()
            sender_name = me_name if is_from_me else self.contacts.resolve(handle_id)
            ts = apple_date_to_datetime(r["date"])

            if target_guid not in by_guid:
                if include_orphans and 2000 <= atype <= 2006:
                    # Only include orphan reactions if they themselves fall inside the date filter
                    if after and ts and ts < after:
                        continue
                    if before and ts and ts > before:
                        continue
                    emoji, label = self._tapback_display(atype, r["associated_message_emoji"])
                    orphans.append(
                        Message(
                            rowid=r["rowid"],
                            guid=r["guid"] or "",
                            chat_id=r["chat_id"],
                            sender_name=sender_name,
                            sender_handle=handle_id,
                            is_from_me=is_from_me,
                            timestamp=ts,
                            text="",
                            orphan_reaction_note=f"[{sender_name} {label.lower()} ({emoji}) an unavailable earlier message]",
                        )
                    )
                continue

            key = (target_guid, part_idx, sender_key)
            if 2000 <= atype <= 2006:
                emoji, label = self._tapback_display(atype, r["associated_message_emoji"])
                active[key] = Reaction(
                    emoji=emoji,
                    label=label,
                    sender_name=sender_name,
                    sender_handle=handle_id,
                    is_from_me=is_from_me,
                    timestamp=ts,
                    part_index=part_idx,
                )
            elif 3000 <= atype <= 3006:
                # Removal cancels the active tapback from this sender on this part
                active.pop(key, None)

        # Attach net active reactions onto their target Message & part_index
        for (target_guid, part_idx, _sender_key), reaction in active.items():
            msg = by_guid.get(target_guid)
            if msg is not None:
                msg.reactions_by_part.setdefault(part_idx, []).append(reaction)

        # Sort reactions chronologically within each part
        for msg in by_guid.values():
            for part_list in msg.reactions_by_part.values():
                part_list.sort(
                    key=lambda rx: rx.timestamp.timestamp() if rx.timestamp else 0.0
                )

        return orphans

    @staticmethod
    def _tapback_display(atype: int, custom_emoji: Optional[str]) -> Tuple[str, str]:
        if atype == 2006 and custom_emoji:
            return custom_emoji, "Reacted"
        return TAPBACK_ADD.get(atype, ("✨", "Reacted"))
