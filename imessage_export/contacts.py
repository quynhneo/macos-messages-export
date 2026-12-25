"""Read-only macOS Contacts (AddressBook) resolver."""

from __future__ import annotations

import glob
import os
import re
import shutil
import sqlite3
import tempfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple


DEFAULT_ADDRESSBOOK_ROOT = os.path.expanduser("~/Library/Application Support/AddressBook")


def normalize_phone_digits(value: str) -> str:
    """Strip all non-digit characters from a phone string."""
    return re.sub(r"\D+", "", value or "")


def looks_like_phone(value: str) -> bool:
    """Heuristic check for whether a query string is a phone number."""
    s = (value or "").strip()
    if not s or "@" in s:
        return False
    digits = normalize_phone_digits(s)
    if len(digits) < 7:
        return False
    # Allow digits, spaces, +, -, (, ), .
    non_phone = re.sub(r"[\d\s+\-().]", "", s)
    return len(non_phone) == 0


def looks_like_email(value: str) -> bool:
    s = (value or "").strip()
    return "@" in s and " " not in s


@dataclass(frozen=True)
class ContactRecord:
    display_name: str
    nickname: str = ""
    phones: Tuple[str, ...] = ()
    emails: Tuple[str, ...] = ()


class ContactResolver:
    """Resolves phone numbers and emails to macOS Contact display names (read-only)."""

    def __init__(self, db_paths: Optional[Sequence[str]] = None) -> None:
        self._by_full_digits: Dict[str, str] = {}
        self._by_last10_digits: Dict[str, str] = {}
        self._by_email: Dict[str, str] = {}
        self._records: List[ContactRecord] = []
        self.warnings: List[str] = []

        paths = list(db_paths) if db_paths is not None else discover_addressbook_dbs()
        for path in paths:
            self._load_db(path)

    def _load_db(self, db_path: str) -> None:
        if not os.path.exists(db_path):
            return
        try:
            with tempfile.TemporaryDirectory(prefix="imsg_ab_") as tmpdir:
                snap = os.path.join(tmpdir, "ab.db")
                shutil.copy2(db_path, snap)
                for suffix in ("-wal", "-shm"):
                    sidecar = db_path + suffix
                    if os.path.exists(sidecar):
                        try:
                            shutil.copy2(sidecar, snap + suffix)
                        except OSError:
                            pass

                conn = sqlite3.connect(f"file:{snap}?mode=ro", uri=True)
                try:
                    self._read_addressbook_conn(conn)
                finally:
                    conn.close()
        except (PermissionError, OSError, sqlite3.Error) as exc:
            self.warnings.append(f"Could not read AddressBook DB ({db_path}): {exc}")

    def _read_addressbook_conn(self, conn: sqlite3.Connection) -> None:
        cur = conn.cursor()
        tables = {
            row[0]
            for row in cur.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            ).fetchall()
        }
        if "ZABCDRECORD" not in tables:
            return

        rec_cols = {
            row[1] for row in cur.execute("PRAGMA table_info(ZABCDRECORD)").fetchall()
        }
        first_col = "ZFIRSTNAME" if "ZFIRSTNAME" in rec_cols else "NULL"
        mid_col = "ZMIDDLENAME" if "ZMIDDLENAME" in rec_cols else "NULL"
        last_col = "ZLASTNAME" if "ZLASTNAME" in rec_cols else "NULL"
        nick_col = "ZNICKNAME" if "ZNICKNAME" in rec_cols else "NULL"
        org_col = "ZORGANIZATION" if "ZORGANIZATION" in rec_cols else "NULL"

        names_by_pk: Dict[int, Tuple[str, str]] = {}
        for row in cur.execute(
            f"SELECT Z_PK, {first_col}, {mid_col}, {last_col}, {nick_col}, {org_col} "
            f"FROM ZABCDRECORD"
        ).fetchall():
            pk, first, mid, last, nick, org = row
            parts = [p.strip() for p in (first, mid, last) if p and str(p).strip()]
            display = " ".join(parts)
            if not display and org and str(org).strip():
                display = str(org).strip()
            if not display and nick and str(nick).strip():
                display = str(nick).strip()
            if display:
                names_by_pk[pk] = (display, str(nick).strip() if nick else "")

        phones_by_pk: Dict[int, List[str]] = {}
        if "ZABCDPHONENUMBER" in tables:
            phone_cols = {
                row[1]
                for row in cur.execute("PRAGMA table_info(ZABCDPHONENUMBER)").fetchall()
            }
            if "ZOWNER" in phone_cols and "ZFULLNUMBER" in phone_cols:
                for owner, num in cur.execute(
                    "SELECT ZOWNER, ZFULLNUMBER FROM ZABCDPHONENUMBER WHERE ZFULLNUMBER IS NOT NULL"
                ).fetchall():
                    if owner in names_by_pk and num:
                        phones_by_pk.setdefault(owner, []).append(str(num))
                        display_name = names_by_pk[owner][0]
                        digits = normalize_phone_digits(str(num))
                        if digits:
                            self._by_full_digits.setdefault(digits, display_name)
                            if len(digits) >= 10:
                                self._by_last10_digits.setdefault(digits[-10:], display_name)

        emails_by_pk: Dict[int, List[str]] = {}
        if "ZABCDEMAILADDRESS" in tables:
            email_cols = {
                row[1]
                for row in cur.execute("PRAGMA table_info(ZABCDEMAILADDRESS)").fetchall()
            }
            addr_col = (
                "ZADDRESSNORMALIZED"
                if "ZADDRESSNORMALIZED" in email_cols
                else ("ZADDRESS" if "ZADDRESS" in email_cols else None)
            )
            if "ZOWNER" in email_cols and addr_col:
                for owner, addr in cur.execute(
                    f"SELECT ZOWNER, {addr_col} FROM ZABCDEMAILADDRESS WHERE {addr_col} IS NOT NULL"
                ).fetchall():
                    if owner in names_by_pk and addr:
                        norm = str(addr).strip().lower()
                        if norm:
                            emails_by_pk.setdefault(owner, []).append(norm)
                            self._by_email.setdefault(norm, names_by_pk[owner][0])

        for pk, (display, nick) in names_by_pk.items():
            self._records.append(
                ContactRecord(
                    display_name=display,
                    nickname=nick,
                    phones=tuple(phones_by_pk.get(pk, ())),
                    emails=tuple(emails_by_pk.get(pk, ())),
                )
            )

    def resolve(self, handle_id: Optional[str]) -> str:
        """Resolve a phone number or Apple ID email to a contact name, or return handle_id."""
        if not handle_id:
            return "Unknown"
        raw = handle_id.strip()
        if not raw:
            return "Unknown"

        if "@" in raw:
            return self._by_email.get(raw.lower(), raw)

        digits = normalize_phone_digits(raw)
        if not digits:
            return raw

        if digits in self._by_full_digits:
            return self._by_full_digits[digits]
        if len(digits) >= 10 and digits[-10:] in self._by_last10_digits:
            return self._by_last10_digits[digits[-10:]]
        return raw


def discover_addressbook_dbs(root: str = DEFAULT_ADDRESSBOOK_ROOT) -> List[str]:
    """Find all macOS AddressBook SQLite databases (top-level + per-source iCloud/local)."""
    if not os.path.isdir(root):
        return []
    candidates: List[str] = []
    # Prefer Sources/* first (iCloud / Exchange / CardDAV contacts live there)
    pattern = os.path.join(root, "Sources", "*", "AddressBook-v22.abcddb")
    candidates.extend(sorted(glob.glob(pattern)))
    top_level = os.path.join(root, "AddressBook-v22.abcddb")
    if os.path.exists(top_level):
        candidates.append(top_level)
    return candidates
