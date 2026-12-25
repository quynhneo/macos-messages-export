"""Pure-Python decoder for macOS Messages `attributedBody` (typedstream) blobs.

On macOS Ventura (13+) and newer, `message.text` is often NULL for iMessages
while the actual text lives in `message.attributedBody` as an archived
`NSAttributedString` in Apple's `typedstream` binary format.
"""

from __future__ import annotations

import struct
from typing import Optional

# Unicode Object Replacement Character used as an inline attachment placeholder
OBJECT_REPLACEMENT_CHAR = "\ufffc"


def decode_attributed_body(blob: Optional[bytes]) -> Optional[str]:
    """Extract the plain UTF-8 string from a macOS `attributedBody` blob.

    Returns None if the blob is empty or cannot be decoded.
    """
    if not blob:
        return None
    if isinstance(blob, memoryview):
        blob = blob.tobytes()
    if not isinstance(blob, (bytes, bytearray)):
        return None

    # Primary strategy: locate the NSString / NSMutableString payload marker
    # In typedstream, the string payload follows `NSString` (or `NSMutableString`)
    # and a `0x2b` ('+') type tag, then a typedstream length prefix, then UTF-8 bytes.
    idx = blob.find(b"NSString")
    if idx != -1:
        # Look for the '+' (0x2b) marker within a small window after NSString
        search_start = idx + len(b"NSString")
        plus_idx = blob.find(b"+", search_start, search_start + 32)
        if plus_idx != -1:
            text = _read_typedstream_string(blob, plus_idx + 1)
            if text is not None:
                return _clean_text(text)

    # Fallback: try finding `\x01+` anywhere in the first 256 bytes
    alt_idx = blob.find(b"\x01+", 0, min(len(blob), 256))
    if alt_idx != -1:
        text = _read_typedstream_string(blob, alt_idx + 2)
        if text is not None:
            return _clean_text(text)

    return None


def _read_typedstream_string(blob: bytes, pos: int) -> Optional[str]:
    """Read a length-prefixed UTF-8 string from a typedstream buffer at `pos`."""
    if pos >= len(blob):
        return None

    first = blob[pos]
    pos += 1

    if first < 0x80:
        length = first
    elif first == 0x81:
        if pos + 2 > len(blob):
            return None
        (length,) = struct.unpack_from("<H", blob, pos)
        pos += 2
    elif first == 0x82:
        if pos + 4 > len(blob):
            return None
        (length,) = struct.unpack_from("<I", blob, pos)
        pos += 4
    elif first == 0x83:
        if pos + 8 > len(blob):
            return None
        (length,) = struct.unpack_from("<Q", blob, pos)
        pos += 8
    else:
        return None

    if length == 0:
        return ""
    if pos + length > len(blob):
        return None

    raw = blob[pos : pos + length]
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("utf-8", errors="replace")


def _clean_text(text: str) -> str:
    """Remove invisible attachment placeholder characters while keeping real text."""
    # Remove U+FFFC (Object Replacement Character) that macOS inserts where attachments sit
    cleaned = text.replace(OBJECT_REPLACEMENT_CHAR, "")
    return cleaned.strip()


def extract_message_text(text: Optional[str], attributed_body: Optional[bytes]) -> str:
    """Return the best available message text from `text` and `attributedBody`."""
    if text:
        cleaned = _clean_text(text)
        if cleaned:
            return cleaned
    decoded = decode_attributed_body(attributed_body)
    if decoded:
        return decoded
    return ""
