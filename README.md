# macOS Messages Export (to Word `.docx` & `.pdf`)

[![CI](https://github.com/quynhneo/macos-messages-export/actions/workflows/ci.yml/badge.svg)](https://github.com/quynhneo/macos-messages-export/actions/workflows/ci.yml)
[![PyPI version](https://img.shields.io/pypi/v/macos-messages-export.svg)](https://pypi.org/project/macos-messages-export/)
[![PyPI downloads](https://img.shields.io/pypi/dm/macos-messages-export.svg)](https://pypi.org/project/macos-messages-export/)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/python-3.9+-blue.svg)](https://www.python.org/downloads/)
[![macOS](https://img.shields.io/badge/platform-macOS-lightgrey.svg)](https://www.apple.com/macos/)

A **strictly read-only** Python CLI tool to export conversations from the macOS Messages app (**iMessage, SMS, MMS, RCS, and Messages in iCloud**) into clean, print-ready **Word (`.docx`)** and **PDF (`.pdf`)** documents—complete with contact names, timestamps, embedded photos, inline quoted replies, and Tapback reactions.

---

## Strictly Read-Only by Design
* **Never automates `Messages.app` or AppleScript** — it is impossible for this tool to send, edit, or delete any message.
* **Snapshots before reading** — copies `~/Library/Messages/chat.db` (plus `-wal`/`-shm`) into a temporary folder and opens SQLite in URI read-only mode (`?mode=ro`), so the live Messages app is never locked or modified.
* **100% local & offline** — no cloud APIs, no telemetry, no data leaves your Mac.

---

## Features
* **Works with all macOS Messages services:** Exports iMessage, SMS/MMS, RCS, and conversations synced via **Messages in iCloud** to your Mac.
* **Word (`.docx`) & PDF (`.pdf`) output:** Export to `.docx`, `.pdf`, or `--format both` in a single command.
* **Contact name resolution:** Automatically maps phone numbers and Apple ID emails to real names from macOS Contacts (read-only).
* **macOS Ventura / Sonoma / Sequoia ready:** Decodes binary `attributedBody` (`typedstream`) message payloads and Sequoia custom emoji Tapbacks.
* **Unambiguous reactions (Tapbacks):**
  * Replays reaction adds and removals chronologically so only net active reactions appear.
  * Attaches reactions directly inside each message card (and directly beneath the specific photo on multi-part messages).
  * Preserves reactions sent *after* your `--before` cutoff date.
* **Inline quoted replies:** Displays a styled quoted callout (`Replying to Alice (...)`) above each reply—even when the quoted message was sent *before* your `--after` cutoff date.
* **Smart photo handling:** Auto-converts **HEIC/HEIF/WebP/TIFF** photos to JPEG/PNG, corrects EXIF rotation, resizes oversized images, and adds clean placeholders for iCloud-offloaded or non-image attachments.
* **Flexible conversation matching:** Search by contact name, phone number, email, or group chat name, with interactive disambiguation and `--merge-contact` to combine a contact's separate phone & Apple ID threads chronologically.

---

## Requirements & Setup

1. **macOS** with Python 3.9+.
2. **Grant Full Disk Access** to your terminal app (System Settings → Privacy & Security → Full Disk Access) so macOS allows reading `~/Library/Messages/chat.db`, `~/Library/Messages/Attachments/`, and `~/Library/Application Support/AddressBook/`.
3. **Install from PyPI:**
   ```bash
   pip install "macos-messages-export[heif]"
   # or with pipx:
   pipx install "macos-messages-export[heif]"
   ```
   *(Or install from source: `git clone https://github.com/quynhneo/macos-messages-export.git && cd macos-messages-export && pip install -e ".[heif]"`. Installing `[heif]` enables native `pillow-heif` decoding; on macOS, the tool also automatically falls back to built-in `sips` for HEIC conversion.)*

---

## Usage

Both `macos-messages-export` and `imessage-export` commands are installed.

### 1. List conversations
```bash
macos-messages-export list
macos-messages-export list --search "Alice"
macos-messages-export list --search "555-123-4567" --dm-only
```

### 2. Export to Word (`.docx`) or PDF (`.pdf`)
```bash
# Export to Word (.docx) by contact name
macos-messages-export export --chat "Alice Smith" -o alice.docx

# Export to PDF (.pdf) — format is auto-detected from the file extension
macos-messages-export export --chat "Alice Smith" -o alice.pdf

# Export BOTH .docx and .pdf with a date range
macos-messages-export export --chat "(555) 123-4567" \
  --after 2025-01-01 --before 2025-12-31 \
  --format both -o alice_2025

# Merge multiple 1-on-1 threads for the same contact (e.g., phone + Apple ID email)
macos-messages-export export --chat "Alice Smith" --merge-contact -o alice_full.pdf

# Export by explicit Chat ID (from `list`) and customize your own display name
macos-messages-export export --chat-id 42 --me-name "Alex" -o chat_42.docx
```

---

## Troubleshooting
* **`Permission denied reading ~/Library/Messages/chat.db`:** Enable Full Disk Access for your terminal app in System Settings → Privacy & Security → Full Disk Access, then restart the terminal.
* **`[Image not downloaded locally: IMG_1234.HEIC]`:** macOS offloaded that older attachment to iCloud. Open the conversation in Messages (or click *Sync Now* in Messages → Settings → iMessage) to download it locally, then re-run the export.

---

## Development & Tests
```bash
pip install -e ".[heif,dev]"
pytest -v
```

## License
[MIT](LICENSE)
