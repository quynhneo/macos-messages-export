"""End-to-end tests for read-only macOS Messages DOCX exporter."""

from __future__ import annotations

import os
import sqlite3
import struct
from datetime import datetime, timezone
from pathlib import Path

import pytest
from docx import Document
from PIL import Image
from pypdf import PdfReader

from imessage_export.attributed_body import decode_attributed_body
from imessage_export.cli import main as cli_main
from imessage_export.contacts import ContactResolver
from imessage_export.db import MessagesDatabase, datetime_to_apple_ns
from imessage_export.docx_export import export_to_docx
from imessage_export.pdf_export import export_to_pdf


def _make_typedstream(text: str) -> bytes:
    """Construct a realistic macOS `attributedBody` typedstream blob."""
    encoded = text.encode("utf-8")
    n = len(encoded)
    if n < 0x80:
        len_bytes = bytes([n])
    elif n < 0x10000:
        len_bytes = b"\x81" + struct.pack("<H", n)
    else:
        len_bytes = b"\x82" + struct.pack("<I", n)
    return (
        b"\x04\x0bstreamtyped\x81\xe8\x03\x84\x01@\x84\x84\x84\x12NSAttributedString"
        b"\x00\x84\x84\x08NSObject\x00\x85\x92\x84\x84\x84\x08NSString\x01\x94\x84\x01+"
        + len_bytes
        + encoded
        + b"\x86\x84\x02iI\x01"
    )


def _ts(year: int, month: int, day: int, hour: int, minute: int = 0) -> int:
    dt = datetime(year, month, day, hour, minute, tzinfo=timezone.utc)
    return datetime_to_apple_ns(dt)


def _create_addressbook_db(path: Path) -> None:
    conn = sqlite3.connect(str(path))
    cur = conn.cursor()
    cur.executescript(
        """
        CREATE TABLE ZABCDRECORD (
            Z_PK INTEGER PRIMARY KEY,
            ZFIRSTNAME TEXT,
            ZMIDDLENAME TEXT,
            ZLASTNAME TEXT,
            ZNICKNAME TEXT,
            ZORGANIZATION TEXT
        );
        CREATE TABLE ZABCDPHONENUMBER (
            Z_PK INTEGER PRIMARY KEY,
            ZOWNER INTEGER,
            ZFULLNUMBER TEXT
        );
        CREATE TABLE ZABCDEMAILADDRESS (
            Z_PK INTEGER PRIMARY KEY,
            ZOWNER INTEGER,
            ZADDRESS TEXT,
            ZADDRESSNORMALIZED TEXT
        );

        INSERT INTO ZABCDRECORD (Z_PK, ZFIRSTNAME, ZLASTNAME) VALUES (1, 'Alice', 'Smith');
        INSERT INTO ZABCDPHONENUMBER (Z_PK, ZOWNER, ZFULLNUMBER) VALUES (1, 1, '(555) 123-4567');
        INSERT INTO ZABCDEMAILADDRESS (Z_PK, ZOWNER, ZADDRESS, ZADDRESSNORMALIZED)
            VALUES (1, 1, 'Alice@Example.com', 'alice@example.com');

        INSERT INTO ZABCDRECORD (Z_PK, ZFIRSTNAME, ZLASTNAME) VALUES (2, 'Bob', 'Jones');
        INSERT INTO ZABCDPHONENUMBER (Z_PK, ZOWNER, ZFULLNUMBER) VALUES (2, 2, '+1 555-987-6543');
        """
    )
    conn.commit()
    conn.close()


def _create_chat_db(path: Path, attachments_dir: Path) -> None:
    # Create a real PNG image attachment and a real PDF attachment
    img_rel = "ab/12/photo.png"
    img_full = attachments_dir / img_rel
    img_full.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (400, 300), color=(30, 144, 255)).save(str(img_full), format="PNG")

    pdf_rel = "cd/34/agenda.pdf"
    pdf_full = attachments_dir / pdf_rel
    pdf_full.parent.mkdir(parents=True, exist_ok=True)
    pdf_full.write_bytes(b"%PDF-1.4 fake pdf")

    conn = sqlite3.connect(str(path))
    cur = conn.cursor()
    cur.executescript(
        """
        CREATE TABLE chat (
            ROWID INTEGER PRIMARY KEY,
            guid TEXT,
            chat_identifier TEXT,
            display_name TEXT,
            service_name TEXT
        );
        CREATE TABLE handle (
            ROWID INTEGER PRIMARY KEY,
            id TEXT
        );
        CREATE TABLE chat_handle_join (
            chat_id INTEGER,
            handle_id INTEGER
        );
        CREATE TABLE message (
            ROWID INTEGER PRIMARY KEY,
            guid TEXT,
            text TEXT,
            attributedBody BLOB,
            handle_id INTEGER,
            is_from_me INTEGER,
            date INTEGER,
            associated_message_guid TEXT,
            associated_message_type INTEGER,
            associated_message_emoji TEXT,
            thread_originator_guid TEXT,
            date_edited INTEGER,
            date_retracted INTEGER
        );
        CREATE TABLE chat_message_join (
            chat_id INTEGER,
            message_id INTEGER
        );
        CREATE TABLE attachment (
            ROWID INTEGER PRIMARY KEY,
            guid TEXT,
            filename TEXT,
            transfer_name TEXT,
            mime_type TEXT,
            uti TEXT,
            total_bytes INTEGER
        );
        CREATE TABLE message_attachment_join (
            message_id INTEGER,
            attachment_id INTEGER
        );
        """
    )

    # Handles
    cur.execute("INSERT INTO handle (ROWID, id) VALUES (1, '+15551234567')")
    cur.execute("INSERT INTO handle (ROWID, id) VALUES (2, 'alice@example.com')")
    cur.execute("INSERT INTO handle (ROWID, id) VALUES (3, '+15559876543')")

    # Chats:
    # 1: DM with Alice (phone)
    # 2: DM with Alice (email - for --merge-contact testing)
    # 3: Group chat with Alice + Bob
    cur.executemany(
        "INSERT INTO chat (ROWID, guid, chat_identifier, display_name, service_name) VALUES (?, ?, ?, ?, ?)",
        [
            (1, "iMessage;-;+15551234567", "+15551234567", "", "iMessage"),
            (2, "iMessage;-;alice@example.com", "alice@example.com", "", "iMessage"),
            (3, "iMessage;+;chat999", "chat999", "Weekend Trip", "iMessage"),
        ],
    )
    cur.executemany(
        "INSERT INTO chat_handle_join (chat_id, handle_id) VALUES (?, ?)",
        [(1, 1), (2, 2), (3, 1), (3, 3)],
    )

    # Messages in Chat 1:
    # M1 (2025-05-20): Sent BEFORE our --after 2025-06-01 filter (will be quoted by M3!)
    # M2 (2025-06-02): Ventura-style attributedBody-only message with photo + text
    # M3 (2025-06-03): Inline reply quoting M1 + edited flag
    # M4 (2025-06-04): Missing iCloud-offloaded photo + PDF attachment
    # R1 (2025-06-02 10:05): Me Likes M2 photo (part 0)
    # R2 (2025-06-02 10:06): Me removes Like on M2 photo (3001)
    # R3 (2025-06-02 10:07): Me Loves M2 photo (2000) -> net active reaction on part 0 is ❤️!
    # R4 (2025-07-05): Alice reacts with custom Sequoia emoji 🎉 (2006) to M3 AFTER --before 2025-06-30!
    messages_rows = [
        (
            1,
            "guid-m1",
            "Are we still on for dinner at 7?",
            None,
            1,
            0,
            _ts(2025, 5, 20, 18, 0),
            None,
            0,
            None,
            None,
            0,
            0,
        ),
        (
            2,
            "guid-m2",
            None,
            _make_typedstream("\ufffcLook at this sunset!"),
            1,
            0,
            _ts(2025, 6, 2, 10, 0),
            None,
            0,
            None,
            None,
            0,
            0,
        ),
        (
            3,
            "guid-m3",
            "Yes! See you at 7 sharp.",
            None,
            0,
            1,
            _ts(2025, 6, 3, 12, 30),
            None,
            0,
            None,
            "guid-m1",
            _ts(2025, 6, 3, 12, 31),
            0,
        ),
        (
            4,
            "guid-m4",
            "Here is the agenda",
            None,
            1,
            0,
            _ts(2025, 6, 4, 9, 0),
            None,
            0,
            None,
            None,
            0,
            0,
        ),
        # Tapback: Me Likes M2 part 0
        (
            5,
            "guid-r1",
            'Liked an image',
            None,
            0,
            1,
            _ts(2025, 6, 2, 10, 5),
            "p:0/guid-m2",
            2001,
            None,
            None,
            0,
            0,
        ),
        # Tapback removal: Me removes Like on M2 part 0
        (
            6,
            "guid-r2",
            'Removed a like from an image',
            None,
            0,
            1,
            _ts(2025, 6, 2, 10, 6),
            "p:0/guid-m2",
            3001,
            None,
            None,
            0,
            0,
        ),
        # Tapback: Me Loves M2 part 0
        (
            7,
            "guid-r3",
            'Loved an image',
            None,
            0,
            1,
            _ts(2025, 6, 2, 10, 7),
            "p:0/guid-m2",
            2000,
            None,
            None,
            0,
            0,
        ),
        # Cross-boundary custom emoji reaction sent in JULY for a JUNE message (M3)
        (
            8,
            "guid-r4",
            'Reacted 🎉 to “Yes! See you at 7 sharp.”',
            None,
            1,
            0,
            _ts(2025, 7, 5, 14, 0),
            "p:0/guid-m3",
            2006,
            "🎉",
            None,
            0,
            0,
        ),
        # Message in Chat 2 (Alice's email thread)
        (
            9,
            "guid-m9",
            "Sent from my iPad!",
            None,
            2,
            0,
            _ts(2025, 6, 5, 16, 0),
            None,
            0,
            None,
            None,
            0,
            0,
        ),
    ]
    cur.executemany(
        """
        INSERT INTO message (
            ROWID, guid, text, attributedBody, handle_id, is_from_me, date,
            associated_message_guid, associated_message_type, associated_message_emoji,
            thread_originator_guid, date_edited, date_retracted
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        messages_rows,
    )

    for mid in range(1, 9):
        cur.execute("INSERT INTO chat_message_join (chat_id, message_id) VALUES (1, ?)", (mid,))
    cur.execute("INSERT INTO chat_message_join (chat_id, message_id) VALUES (2, 9)")

    # Attachments
    cur.executemany(
        """
        INSERT INTO attachment (ROWID, guid, filename, transfer_name, mime_type, uti, total_bytes)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        [
            (1, "att-1", f"~/Library/Messages/Attachments/{img_rel}", "photo.png", "image/png", "public.png", 1234),
            (2, "att-2", "~/Library/Messages/Attachments/zz/99/offloaded.heic", "offloaded.heic", "image/heic", "public.heic", 50000),
            (3, "att-3", f"~/Library/Messages/Attachments/{pdf_rel}", "agenda.pdf", "application/pdf", "com.adobe.pdf", 2048),
        ],
    )
    cur.executemany(
        "INSERT INTO message_attachment_join (message_id, attachment_id) VALUES (?, ?)",
        [(2, 1), (4, 2), (4, 3)],
    )

    conn.commit()
    conn.close()


def test_attributed_body_short_and_long() -> None:
    short = "Hello, world! 👋"
    assert decode_attributed_body(_make_typedstream(short)) == short

    long_text = "A" * 350 + " 🚀 end"
    assert decode_attributed_body(_make_typedstream(long_text)) == long_text


def test_contacts_and_chat_matching(tmp_path: Path) -> None:
    ab_path = tmp_path / "AddressBook-v22.abcddb"
    chat_db = tmp_path / "chat.db"
    att_dir = tmp_path / "Attachments"
    _create_addressbook_db(ab_path)
    _create_chat_db(chat_db, att_dir)

    contacts = ContactResolver(db_paths=[str(ab_path)])
    assert contacts.resolve("+15551234567") == "Alice Smith"
    assert contacts.resolve("555-123-4567") == "Alice Smith"
    assert contacts.resolve("alice@example.com") == "Alice Smith"

    with MessagesDatabase(str(chat_db), contacts=contacts, attachments_root=str(att_dir)) as db:
        # Phone search matches Alice's phone DM + group chat containing Alice
        phone_matches = db.find_chats("(555) 123-4567", dm_only=True)
        assert [c.chat_id for c in phone_matches] == [1]

        # Name search with dm_only finds both Alice's phone and email DMs
        name_dms = db.find_chats("Alice Smith", dm_only=True)
        assert {c.chat_id for c in name_dms} == {1, 2}

        # Group name search
        grp = db.find_chats("Weekend Trip")
        assert [c.chat_id for c in grp] == [3]


def test_cross_boundary_quotes_reactions_and_docx(tmp_path: Path) -> None:
    ab_path = tmp_path / "AddressBook-v22.abcddb"
    chat_db = tmp_path / "chat.db"
    att_dir = tmp_path / "Attachments"
    out_docx = tmp_path / "alice_june.docx"
    _create_addressbook_db(ab_path)
    _create_chat_db(chat_db, att_dir)

    contacts = ContactResolver(db_paths=[str(ab_path)])
    after = datetime(2025, 6, 1, 0, 0, tzinfo=timezone.utc)
    before = datetime(2025, 6, 30, 23, 59, 59, tzinfo=timezone.utc)

    with MessagesDatabase(str(chat_db), contacts=contacts, attachments_root=str(att_dir)) as db:
        data = db.export_chats(chat_ids=[1], after=after, before=before, me_name="Alex")

    # Only June messages (M2, M3, M4) should appear — M1 (May) is excluded from main timeline
    assert [m.guid for m in data.messages] == ["guid-m2", "guid-m3", "guid-m4"]

    m2, m3, m4 = data.messages
    # M2: decoded attributedBody + photo + net active reaction ❤️ (Like was removed!)
    assert m2.text == "Look at this sunset!"
    assert m2.sender_name == "Alice Smith"
    assert len(m2.attachments) == 1
    assert len(m2.all_reactions) == 1
    assert m2.all_reactions[0].emoji == "❤️"
    assert m2.all_reactions[0].sender_name == "Alex"

    # M3: quotes M1 (from May, BEFORE --after!) and carries Alice's 🎉 reaction (from July, AFTER --before!)
    assert m3.quoted_message is not None
    assert m3.quoted_message.sender_name == "Alice Smith"
    assert "dinner at 7" in m3.quoted_message.text
    assert m3.is_edited is True
    assert len(m3.all_reactions) == 1
    assert m3.all_reactions[0].emoji == "🎉"
    assert m3.all_reactions[0].sender_name == "Alice Smith"

    # Export to DOCX and verify rendered content & embedded image
    export_to_docx(data, str(out_docx))
    assert out_docx.exists()

    doc = Document(str(out_docx))
    # 3 message cards (1 table per message)
    assert len(doc.tables) == 3
    # 1 embedded inline image (photo.png)
    assert len(doc.inline_shapes) == 1

    card_texts = ["\n".join(p.text for p in t.rows[0].cells[0].paragraphs) for t in doc.tables]
    # Card 0 (M2): has text, photo reaction attached directly inside M2's card
    assert "Look at this sunset!" in card_texts[0]
    assert "Reactions to photo:" in card_texts[0]
    assert "❤️ Loved by Alex" in card_texts[0]
    assert "Liked" not in card_texts[0]  # Removed tapback must NOT appear

    # Card 1 (M3): has quoted May message + July custom emoji reaction inside M3's card
    assert "Replying to Alice Smith" in card_texts[1]
    assert "Are we still on for dinner at 7?" in card_texts[1]
    assert "[Edited]" in card_texts[1]
    assert "🎉 Reacted by Alice Smith" in card_texts[1]

    # Card 2 (M4): has offloaded placeholder + PDF attachment label
    assert "Image not downloaded locally: offloaded.heic" in card_texts[2]
    assert "Attachment: agenda.pdf" in card_texts[2]


def test_cli_export_and_merge_contact(tmp_path: Path, monkeypatch) -> None:
    ab_path = tmp_path / "AddressBook-v22.abcddb"
    chat_db = tmp_path / "chat.db"
    att_dir = tmp_path / "Attachments"
    out_docx = tmp_path / "merged.docx"
    _create_addressbook_db(ab_path)
    _create_chat_db(chat_db, att_dir)

    # Point ContactResolver discovery to our synthetic AddressBook
    monkeypatch.setattr(
        "imessage_export.contacts.discover_addressbook_dbs",
        lambda root=None: [str(ab_path)],
    )

    rc = cli_main(
        [
            "export",
            "--db",
            str(chat_db),
            "--attachments-root",
            str(att_dir),
            "--chat",
            "Alice Smith",
            "--merge-contact",
            "--after",
            "2025-06-01",
            "--before",
            "2025-06-30",
            "--output",
            str(out_docx),
        ]
    )
    assert rc == 0
    assert out_docx.exists()

    doc = Document(str(out_docx))
    # Merged June messages across Alice's phone (M2, M3, M4) + email (M9) = 4 cards
    assert len(doc.tables) == 4
    all_text = "\n".join(
        p.text for t in doc.tables for p in t.rows[0].cells[0].paragraphs
    )
    assert "Sent from my iPad!" in all_text


def test_pdf_export_and_cli_formats(tmp_path: Path, monkeypatch) -> None:
    ab_path = tmp_path / "AddressBook-v22.abcddb"
    chat_db = tmp_path / "chat.db"
    att_dir = tmp_path / "Attachments"
    out_pdf = tmp_path / "alice_june.pdf"
    _create_addressbook_db(ab_path)
    _create_chat_db(chat_db, att_dir)

    monkeypatch.setattr(
        "imessage_export.contacts.discover_addressbook_dbs",
        lambda root=None: [str(ab_path)],
    )

    # 1. Auto-detect PDF format from .pdf output extension
    rc = cli_main(
        [
            "export",
            "--db",
            str(chat_db),
            "--attachments-root",
            str(att_dir),
            "--chat-id",
            "1",
            "--after",
            "2025-06-01",
            "--before",
            "2025-06-30",
            "--me-name",
            "Alex",
            "--output",
            str(out_pdf),
        ]
    )
    assert rc == 0
    assert out_pdf.exists()
    assert out_pdf.stat().st_size > 1000

    reader = PdfReader(str(out_pdf))
    assert len(reader.pages) >= 1
    pdf_text = "\n".join(page.extract_text() or "" for page in reader.pages)
    assert "Messages: Alice Smith" in pdf_text
    assert "Look at this sunset!" in pdf_text
    assert "Replying to Alice Smith" in pdf_text
    assert "Are we still on for dinner at 7?" in pdf_text
    assert "Loved by Alex" in pdf_text
    assert "Reacted by Alice Smith" in pdf_text
    assert "Image not downloaded locally: offloaded.heic" in pdf_text
    assert "Attachment: agenda.pdf" in pdf_text
    # Verify at least 1 embedded image inside the PDF
    total_images = sum(len(page.images) for page in reader.pages)
    assert total_images >= 1

    # 2. Export BOTH .docx and .pdf in one command
    both_base = tmp_path / "alice_both"
    rc_both = cli_main(
        [
            "export",
            "--db",
            str(chat_db),
            "--attachments-root",
            str(att_dir),
            "--chat-id",
            "1",
            "--format",
            "both",
            "--output",
            str(both_base),
        ]
    )
    assert rc_both == 0
    assert (tmp_path / "alice_both.docx").exists()
    assert (tmp_path / "alice_both.pdf").exists()
