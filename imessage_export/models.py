"""Data models for read-only macOS Messages export."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Dict, List, Optional


@dataclass(frozen=True)
class Participant:
    handle_id: str  # Raw phone number or Apple ID email
    display_name: str  # Resolved contact name or handle_id fallback


@dataclass
class ChatInfo:
    chat_id: int
    guid: str
    chat_identifier: str
    display_name: str  # Group display_name from chat.db (may be empty)
    service_name: str
    participants: List[Participant] = field(default_factory=list)
    message_count: int = 0
    last_message_date: Optional[datetime] = None

    @property
    def is_group(self) -> bool:
        return len(self.participants) > 1 or bool(self.display_name)

    @property
    def title(self) -> str:
        if self.display_name:
            return self.display_name
        if self.participants:
            return ", ".join(p.display_name for p in self.participants)
        return self.chat_identifier or f"Chat #{self.chat_id}"


@dataclass
class Attachment:
    attachment_id: int
    guid: str
    filename: Optional[str]  # Original path from chat.db (may start with ~)
    resolved_path: Optional[str]  # Expanded absolute path on disk
    transfer_name: str
    mime_type: str
    uti: str
    total_bytes: int = 0
    part_index: int = 0  # Position within message parts

    @property
    def is_image(self) -> bool:
        mt = (self.mime_type or "").lower()
        if mt.startswith("image/"):
            return True
        name = (self.transfer_name or self.filename or "").lower()
        return name.endswith(
            (".jpg", ".jpeg", ".png", ".heic", ".heif", ".gif", ".webp", ".tiff", ".tif", ".bmp")
        )


@dataclass
class Reaction:
    emoji: str
    label: str  # e.g., "Loved", "Liked", "Reacted"
    sender_name: str
    sender_handle: str
    is_from_me: bool
    timestamp: Optional[datetime]
    part_index: int = 0


@dataclass
class QuotedMessage:
    guid: str
    sender_name: str
    timestamp: Optional[datetime]
    text: str
    attachment_labels: List[str] = field(default_factory=list)
    unavailable: bool = False

    def preview_text(self, max_len: int = 160) -> str:
        if self.unavailable:
            return "[Original message unavailable]"
        parts: List[str] = []
        if self.text:
            cleaned = " ".join(self.text.split())
            if len(cleaned) > max_len:
                cleaned = cleaned[: max_len - 1].rstrip() + "…"
            parts.append(cleaned)
        if self.attachment_labels:
            parts.append(" ".join(self.attachment_labels))
        return " ".join(parts) if parts else "[Empty message]"


@dataclass
class Message:
    rowid: int
    guid: str
    chat_id: int
    sender_name: str
    sender_handle: str
    is_from_me: bool
    timestamp: Optional[datetime]
    text: str
    attachments: List[Attachment] = field(default_factory=list)
    reactions_by_part: Dict[int, List[Reaction]] = field(default_factory=dict)
    quoted_message: Optional[QuotedMessage] = None
    is_edited: bool = False
    is_retracted: bool = False
    orphan_reaction_note: Optional[str] = None  # Only set if an orphan reaction couldn't match a parent

    @property
    def all_reactions(self) -> List[Reaction]:
        result: List[Reaction] = []
        for part_idx in sorted(self.reactions_by_part.keys()):
            result.extend(self.reactions_by_part[part_idx])
        return result


@dataclass
class ExportData:
    title: str
    chats: List[ChatInfo]
    participants: List[Participant]
    messages: List[Message]
    after: Optional[datetime] = None
    before: Optional[datetime] = None
    me_name: str = "Me"
