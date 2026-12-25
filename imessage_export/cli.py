"""Command-line interface for read-only macOS Messages DOCX export."""

from __future__ import annotations

import argparse
import re
import sys
from datetime import datetime
from typing import List, Optional, Sequence

from .contacts import ContactResolver
from .db import DEFAULT_CHAT_DB_PATH, MessagesDatabase
from .docx_export import export_to_docx
from .models import ChatInfo
from .pdf_export import export_to_pdf


def parse_user_date(value: str, is_end: bool = False) -> datetime:
    """Parse YYYY-MM-DD or ISO-8601 date/datetime into a timezone-aware local datetime."""
    raw = value.strip()
    # Date-only: YYYY-MM-DD
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw):
        dt = datetime.strptime(raw, "%Y-%m-%d")
        if is_end:
            dt = dt.replace(hour=23, minute=59, second=59, microsecond=999999)
        return dt.astimezone()

    # Full or partial ISO datetime
    try:
        dt = datetime.fromisoformat(raw.replace("Z", "+00:00"))
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            f"Invalid date '{value}'. Use YYYY-MM-DD or YYYY-MM-DDTHH:MM:SS."
        ) from exc

    if dt.tzinfo is None:
        return dt.astimezone()
    return dt.astimezone()


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r"[^\w\-.]+", "_", name.strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned or "messages"


def build_default_output_path(
    title: str, after_raw: Optional[str], before_raw: Optional[str], ext: str = "docx"
) -> str:
    parts = ["messages", sanitize_filename(title)[:50]]
    if after_raw:
        parts.append(f"from_{sanitize_filename(after_raw)}")
    if before_raw:
        parts.append(f"to_{sanitize_filename(before_raw)}")
    return "_".join(parts) + f".{ext}"


def resolve_export_formats(
    explicit_format: Optional[str], output_path: Optional[str]
) -> List[str]:
    """Determine which output format(s) to generate ('docx', 'pdf', or both)."""
    if explicit_format:
        fmt = explicit_format.lower()
        if fmt == "both":
            return ["docx", "pdf"]
        return [fmt]
    if output_path:
        lower = output_path.lower()
        if lower.endswith(".pdf"):
            return ["pdf"]
        if lower.endswith(".docx"):
            return ["docx"]
    return ["docx"]


def format_chat_table(chats: Sequence[ChatInfo]) -> str:
    lines: List[str] = []
    header = f"{'ID':>5}  {'Type':<6}  {'Msgs':>6}  {'Last Active':<19}  {'Title / Participants'}"
    lines.append(header)
    lines.append("-" * len(header))
    for c in chats:
        kind = "Group" if c.is_group else "DM"
        last_str = (
            c.last_message_date.strftime("%Y-%m-%d %H:%M")
            if c.last_message_date
            else "—"
        )
        handles = ", ".join(p.handle_id for p in c.participants[:3])
        if len(c.participants) > 3:
            handles += f", +{len(c.participants) - 3} more"
        title_col = c.title
        if handles and handles != title_col:
            title_col = f"{title_col} [{handles}]"
        lines.append(
            f"{c.chat_id:>5}  {kind:<6}  {c.message_count:>6}  {last_str:<19}  {title_col}"
        )
    return "\n".join(lines)


def _resolve_chat_selection(
    db: MessagesDatabase,
    chat_query: Optional[str],
    chat_ids: Optional[List[int]],
    dm_only: bool,
    merge_contact: bool,
    non_interactive: bool,
) -> List[int]:
    if chat_ids:
        return chat_ids

    if not chat_query:
        raise SystemExit("Error: provide --chat <name/phone/email> or --chat-id <ID>.")

    matches = db.find_chats(chat_query, dm_only=dm_only)
    if not matches:
        raise SystemExit(
            f"No chats matched '{chat_query}'. Run `imessage-export list` to see available chats."
        )

    if len(matches) == 1:
        return [matches[0].chat_id]

    if merge_contact:
        dm_matches = [c for c in matches if not c.is_group]
        if dm_matches:
            return [c.chat_id for c in dm_matches]
        return [c.chat_id for c in matches]

    if non_interactive or not sys.stdin.isatty():
        print(f"Multiple chats matched '{chat_query}':", file=sys.stderr)
        print(format_chat_table(matches), file=sys.stderr)
        print(
            "\nRe-run with --chat-id <ID>, --dm-only, or --merge-contact.",
            file=sys.stderr,
        )
        raise SystemExit(2)

    print(f"\nMultiple chats matched '{chat_query}':")
    for idx, c in enumerate(matches, start=1):
        kind = "Group" if c.is_group else "DM"
        last_s = (
            c.last_message_date.strftime("%Y-%m-%d %H:%M")
            if c.last_message_date
            else "—"
        )
        handles = ", ".join(p.handle_id for p in c.participants[:3])
        print(
            f"  [{idx}] {c.title} ({kind}, {c.message_count} msgs, last {last_s}) [{handles}]"
        )
    print("  [all] Merge all matching chats above")

    while True:
        choice = input("\nSelect chat number (or 'all', 'q' to cancel): ").strip().lower()
        if choice in ("q", "quit", "exit"):
            raise SystemExit(0)
        if choice == "all":
            return [c.chat_id for c in matches]
        if choice.isdigit():
            num = int(choice)
            if 1 <= num <= len(matches):
                return [matches[num - 1].chat_id]
        print("Invalid selection. Enter a number from the list, 'all', or 'q'.")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="imessage-export",
        description="Read-only macOS Messages exporter to DOCX (never sends or modifies messages).",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # list subcommand
    p_list = sub.add_parser("list", help="List available conversations.")
    p_list.add_argument("--search", "-s", help="Filter by contact name, phone, email, or group name.")
    p_list.add_argument("--dm-only", action="store_true", help="Only show 1-on-1 conversations.")
    p_list.add_argument("--limit", "-n", type=int, default=40, help="Maximum chats to display (default: 40).")
    p_list.add_argument("--db", default=DEFAULT_CHAT_DB_PATH, help="Path to chat.db (default: ~/Library/Messages/chat.db).")

    # export subcommand
    p_exp = sub.add_parser("export", help="Export a conversation to styled .docx and/or .pdf.")
    p_exp.add_argument("--chat", "-c", help="Sender name, phone number, email, or group name.")
    p_exp.add_argument(
        "--chat-id",
        type=int,
        nargs="+",
        help="Explicit chat ID(s) from `imessage-export list`.",
    )
    p_exp.add_argument("--after", help="Include messages on or after this date (YYYY-MM-DD or ISO datetime).")
    p_exp.add_argument("--before", help="Include messages on or before this date (YYYY-MM-DD or ISO datetime).")
    p_exp.add_argument(
        "--format",
        "-f",
        choices=("docx", "pdf", "both"),
        default=None,
        help="Output format: docx, pdf, or both (default: inferred from --output extension, or docx).",
    )
    p_exp.add_argument("--output", "-o", help="Output file path (.docx or .pdf; auto-generated if omitted).")
    p_exp.add_argument("--me-name", default="Me", help="Display name for your own messages (default: Me).")
    p_exp.add_argument("--dm-only", action="store_true", help="Restrict --chat matching to 1-on-1 chats.")
    p_exp.add_argument(
        "--merge-contact",
        action="store_true",
        help="Automatically merge multiple 1-on-1 threads matching the same contact (e.g. phone + email).",
    )
    p_exp.add_argument(
        "--include-orphan-reactions",
        action="store_true",
        help="Show reactions whose original message is missing/deleted locally.",
    )
    p_exp.add_argument(
        "--max-image-px",
        type=int,
        default=1400,
        help="Maximum image dimension in pixels before resizing (default: 1400).",
    )
    p_exp.add_argument("--db", default=DEFAULT_CHAT_DB_PATH, help="Path to chat.db.")
    p_exp.add_argument("--attachments-root", help="Optional override directory for attachments.")
    p_exp.add_argument(
        "--non-interactive",
        action="store_true",
        help="Fail instead of prompting when multiple chats match.",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    contacts = ContactResolver()
    if contacts.warnings:
        for w in contacts.warnings:
            print(f"Warning: {w}", file=sys.stderr)

    with MessagesDatabase(
        db_path=args.db,
        contacts=contacts,
        attachments_root=getattr(args, "attachments_root", None),
    ) as db:
        if args.command == "list":
            chats = (
                db.find_chats(args.search, dm_only=args.dm_only)
                if args.search
                else db.list_chats()
            )
            if args.dm_only and not args.search:
                chats = [c for c in chats if not c.is_group]
            shown = chats[: args.limit] if args.limit > 0 else chats
            if not shown:
                print("No chats found.")
                return 0
            print(format_chat_table(shown))
            if len(chats) > len(shown):
                print(f"\nShowing {len(shown)} of {len(chats)} chats. Use --limit 0 to show all.")
            return 0

        if args.command == "export":
            after_dt = parse_user_date(args.after, is_end=False) if args.after else None
            before_dt = parse_user_date(args.before, is_end=True) if args.before else None
            if after_dt and before_dt and after_dt > before_dt:
                raise SystemExit("Error: --after date must be earlier than --before date.")

            selected_ids = _resolve_chat_selection(
                db=db,
                chat_query=args.chat,
                chat_ids=args.chat_id,
                dm_only=args.dm_only,
                merge_contact=args.merge_contact,
                non_interactive=args.non_interactive,
            )

            data = db.export_chats(
                chat_ids=selected_ids,
                after=after_dt,
                before=before_dt,
                me_name=args.me_name,
                include_orphan_reactions=args.include_orphan_reactions,
            )

            formats = resolve_export_formats(args.format, args.output)
            saved_paths: List[str] = []
            for fmt in formats:
                if args.output:
                    if len(formats) == 1:
                        out_path = args.output
                    else:
                        base = re.sub(r"\.(docx|pdf)$", "", args.output, flags=re.IGNORECASE)
                        out_path = f"{base}.{fmt}"
                else:
                    out_path = build_default_output_path(
                        data.title, args.after, args.before, ext=fmt
                    )

                if fmt == "docx":
                    saved = export_to_docx(data, out_path, max_image_px=args.max_image_px)
                else:
                    saved = export_to_pdf(data, out_path, max_image_px=args.max_image_px)
                saved_paths.append(saved)

            print(
                f"Exported {len(data.messages)} messages from '{data.title}' to: "
                + ", ".join(saved_paths)
            )
            return 0

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
