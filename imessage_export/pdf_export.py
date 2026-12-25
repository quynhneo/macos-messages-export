"""Styled PDF exporter for macOS Messages conversations (powered by ReportLab)."""

from __future__ import annotations

import io
import os
from datetime import datetime
from typing import List, Optional, Set, Tuple
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable,
    Image as RLImage,
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from .docx_export import format_date_divider, format_short_timestamp, format_timestamp
from .media import prepare_attachment_for_docx
from .models import ExportData, Message, Reaction

# Palette matching the DOCX exporter
HEX_ME_BG = colors.HexColor("#EFF6FF")
HEX_ME_BORDER = colors.HexColor("#2563EB")
HEX_ME_NAME = "#1D4ED8"

HEX_OTHER_BG = colors.HexColor("#F8FAFC")
HEX_OTHER_BORDER = colors.HexColor("#64748B")
HEX_OTHER_NAME = "#0F172A"

HEX_CARD_EDGE = colors.HexColor("#E2E8F0")
HEX_QUOTE_BG = colors.HexColor("#F1F5F9")
HEX_QUOTE_BORDER = colors.HexColor("#94A3B8")
HEX_MUTED = colors.HexColor("#64748B")
HEX_BODY = colors.HexColor("#1E293B")
HEX_REACTION = colors.HexColor("#334155")
HEX_DIVIDER = colors.HexColor("#475569")

MAX_PDF_IMAGE_WIDTH_IN = 4.4
MAX_PDF_IMAGE_HEIGHT_IN = 5.2

_FONTS_REGISTERED = False
_FONT_REGULAR = "Helvetica"
_FONT_BOLD = "Helvetica-Bold"
_FONT_ITALIC = "Helvetica-Oblique"


def _ensure_fonts() -> Tuple[str, str, str]:
    """Register macOS Unicode TrueType fonts when available for broad character support."""
    global _FONTS_REGISTERED, _FONT_REGULAR, _FONT_BOLD, _FONT_ITALIC
    if _FONTS_REGISTERED:
        return _FONT_REGULAR, _FONT_BOLD, _FONT_ITALIC

    _FONTS_REGISTERED = True
    unicode_ttf = "/System/Library/Fonts/Supplemental/Arial Unicode.ttf"
    bold_ttf = "/System/Library/Fonts/Supplemental/Arial Bold.ttf"
    italic_ttf = "/System/Library/Fonts/Supplemental/Arial Italic.ttf"

    try:
        if os.path.exists(unicode_ttf):
            pdfmetrics.registerFont(TTFont("MacUnicode", unicode_ttf))
            _FONT_REGULAR = "MacUnicode"
            if os.path.exists(bold_ttf):
                pdfmetrics.registerFont(TTFont("MacUnicode-Bold", bold_ttf))
                _FONT_BOLD = "MacUnicode-Bold"
            else:
                _FONT_BOLD = "MacUnicode"
            if os.path.exists(italic_ttf):
                pdfmetrics.registerFont(TTFont("MacUnicode-Italic", italic_ttf))
                _FONT_ITALIC = "MacUnicode-Italic"
            else:
                _FONT_ITALIC = "MacUnicode"
    except Exception:
        # Fall back cleanly to built-in Helvetica family
        _FONT_REGULAR = "Helvetica"
        _FONT_BOLD = "Helvetica-Bold"
        _FONT_ITALIC = "Helvetica-Oblique"

    return _FONT_REGULAR, _FONT_BOLD, _FONT_ITALIC


def _draw_page_footer(canvas, doc) -> None:
    canvas.saveState()
    font_reg, _, _ = _ensure_fonts()
    canvas.setFont(font_reg, 8)
    canvas.setFillColor(HEX_MUTED)
    canvas.drawRightString(
        doc.pagesize[0] - doc.rightMargin,
        0.42 * inch,
        f"Page {doc.page}",
    )
    canvas.restoreState()


def _xml_text(text: str) -> str:
    """Escape text for ReportLab Paragraph XML and preserve line breaks."""
    return escape(text).replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br/>")


def export_to_pdf(
    data: ExportData,
    output_path: str,
    max_image_px: int = 1400,
) -> str:
    """Write `ExportData` to a formatted `.pdf` file and return its path."""
    parent_dir = os.path.dirname(os.path.abspath(output_path))
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)

    font_reg, font_bold, font_italic = _ensure_fonts()

    doc = SimpleDocTemplate(
        output_path,
        pagesize=letter,
        leftMargin=0.7 * inch,
        rightMargin=0.7 * inch,
        topMargin=0.7 * inch,
        bottomMargin=0.75 * inch,
        title=f"Messages: {data.title}",
        author="macos-messages-export (read-only)",
    )
    card_width = doc.width

    styles = {
        "title": ParagraphStyle(
            "Title",
            fontName=font_bold,
            fontSize=16,
            leading=20,
            textColor=colors.HexColor(HEX_OTHER_NAME),
            spaceAfter=4,
        ),
        "meta": ParagraphStyle(
            "Meta",
            fontName=font_reg,
            fontSize=8.5,
            leading=12,
            textColor=HEX_MUTED,
            spaceAfter=6,
        ),
        "divider": ParagraphStyle(
            "Divider",
            fontName=font_bold,
            fontSize=8.5,
            leading=12,
            alignment=1,  # center
            textColor=HEX_DIVIDER,
            spaceBefore=8,
            spaceAfter=5,
            keepWithNext=True,
        ),
        "header": ParagraphStyle(
            "MsgHeader",
            fontName=font_reg,
            fontSize=9.5,
            leading=13,
            textColor=HEX_BODY,
            spaceAfter=3,
        ),
        "body": ParagraphStyle(
            "MsgBody",
            fontName=font_reg,
            fontSize=9.5,
            leading=13.5,
            textColor=HEX_BODY,
            spaceAfter=2,
        ),
        "muted_italic": ParagraphStyle(
            "MutedItalic",
            fontName=font_italic,
            fontSize=9,
            leading=12.5,
            textColor=HEX_MUTED,
            spaceAfter=2,
        ),
        "quote_header": ParagraphStyle(
            "QuoteHeader",
            fontName=font_bold,
            fontSize=8,
            leading=11,
            textColor=HEX_MUTED,
            spaceAfter=1,
        ),
        "quote_body": ParagraphStyle(
            "QuoteBody",
            fontName=font_italic,
            fontSize=8.5,
            leading=11.5,
            textColor=HEX_MUTED,
        ),
        "reactions": ParagraphStyle(
            "Reactions",
            fontName=font_reg,
            fontSize=8.2,
            leading=11.5,
            textColor=HEX_REACTION,
            spaceBefore=3,
        ),
    }

    story: List[object] = []

    # 1. Header / Metadata block
    story.append(Paragraph(_xml_text(f"Messages: {data.title}"), styles["title"]))
    meta_lines: List[str] = []
    if data.participants:
        part_str = ", ".join(
            f"{p.display_name} ({p.handle_id})"
            if p.display_name != p.handle_id
            else p.handle_id
            for p in data.participants
        )
        meta_lines.append(f"Participants: {data.me_name}, {part_str}")
    else:
        meta_lines.append(f"Participants: {data.me_name}")

    if data.after or data.before:
        after_s = format_timestamp(data.after) if data.after else "Beginning"
        before_s = format_timestamp(data.before) if data.before else "Latest"
        meta_lines.append(f"Filter range: {after_s} -> {before_s}")

    dated = [m.timestamp for m in data.messages if m.timestamp is not None]
    if dated:
        meta_lines.append(
            f"Messages span: {format_timestamp(min(dated))} -> {format_timestamp(max(dated))}"
        )
    meta_lines.append(f"Total messages: {len(data.messages)}")
    meta_lines.append(
        f"Exported: {format_timestamp(datetime.now().astimezone())} (read-only export)"
    )

    story.append(Paragraph("<br/>".join(escape(line) for line in meta_lines), styles["meta"]))
    story.append(HRFlowable(width="100%", thickness=0.75, color=colors.HexColor("#CBD5E1")))
    story.append(Spacer(1, 6))

    # 2. Messages timeline
    if not data.messages:
        story.append(
            Paragraph(
                "No messages found for the selected chat and date range.",
                styles["muted_italic"],
            )
        )
    else:
        last_date_key: Optional[str] = None
        for msg in data.messages:
            if msg.timestamp is not None:
                date_key = msg.timestamp.strftime("%Y-%m-%d")
                if date_key != last_date_key:
                    story.append(
                        Paragraph(
                            f"—  {escape(format_date_divider(msg.timestamp))}  —",
                            styles["divider"],
                        )
                    )
                    last_date_key = date_key
            card = _build_message_card(
                msg=msg,
                card_width=card_width,
                styles=styles,
                font_bold=font_bold,
                font_italic=font_italic,
                max_image_px=max_image_px,
            )
            story.append(KeepTogether([card, Spacer(1, 6)]))

    doc.build(story, onFirstPage=_draw_page_footer, onLaterPages=_draw_page_footer)
    return output_path


def _build_message_card(
    msg: Message,
    card_width: float,
    styles: dict,
    font_bold: str,
    font_italic: str,
    max_image_px: int,
) -> Table:
    inner_width = card_width - 22  # account for cell left/right padding
    flowables: List[object] = []

    # Header: sender + timestamp + badges
    name_color = HEX_ME_NAME if msg.is_from_me else HEX_OTHER_NAME
    header_html = (
        f'<font name="{font_bold}" color="{name_color}">{escape(msg.sender_name)}</font>'
        f'&nbsp;&nbsp;&nbsp;'
        f'<font size="8" color="#64748B">{escape(format_timestamp(msg.timestamp))}</font>'
    )
    if msg.is_edited:
        header_html += f'&nbsp;&nbsp;<font name="{font_italic}" size="8" color="#64748B">[Edited]</font>'
    if msg.is_retracted:
        header_html += f'&nbsp;&nbsp;<font name="{font_italic}" size="8" color="#64748B">[Unsent]</font>'
    flowables.append(Paragraph(header_html, styles["header"]))

    # Inline quoted reply callout
    if msg.quoted_message is not None:
        q = msg.quoted_message
        q_header_parts = [f"Replying to {q.sender_name}"]
        if q.timestamp is not None:
            q_header_parts.append(f"({format_timestamp(q.timestamp)})")
        q_inner = [
            Paragraph(escape(" ".join(q_header_parts) + ":"), styles["quote_header"]),
            Paragraph(_xml_text(q.preview_text()), styles["quote_body"]),
        ]
        quote_tbl = Table([[q_inner]], colWidths=[inner_width - 10])
        quote_tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), HEX_QUOTE_BG),
                    ("LINEBEFORE", (0, 0), (0, -1), 2.5, HEX_QUOTE_BORDER),
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        flowables.append(quote_tbl)
        flowables.append(Spacer(1, 4))

    # Orphan reaction note
    if msg.orphan_reaction_note:
        flowables.append(Paragraph(_xml_text(msg.orphan_reaction_note), styles["muted_italic"]))
    else:
        rendered_reaction_parts: Set[int] = set()
        has_multiple_parts = (len(msg.attachments) > 1) or (
            bool(msg.attachments) and bool(msg.text)
        )

        # Attachments
        for att in msg.attachments:
            prepared = prepare_attachment_for_docx(att, max_px=max_image_px)
            if prepared.is_embedded_image and prepared.image_bytes:
                w_pt, h_pt = _compute_pdf_image_size(
                    prepared.width_px, prepared.height_px, max_width_pt=min(inner_width - 4, MAX_PDF_IMAGE_WIDTH_IN * inch)
                )
                flowables.append(Spacer(1, 2))
                flowables.append(
                    RLImage(io.BytesIO(prepared.image_bytes), width=w_pt, height=h_pt, hAlign="LEFT")
                )
                flowables.append(Spacer(1, 2))
            else:
                flowables.append(Paragraph(_xml_text(prepared.label), styles["muted_italic"]))

            if has_multiple_parts and att.part_index in msg.reactions_by_part:
                part_rx = msg.reactions_by_part[att.part_index]
                if part_rx:
                    prefix = "Reactions to photo" if att.is_image else "Reactions to attachment"
                    flowables.append(_build_reactions_paragraph(part_rx, prefix, styles["reactions"], font_bold))
                    rendered_reaction_parts.add(att.part_index)

        # Body text
        if msg.text:
            flowables.append(Paragraph(_xml_text(msg.text), styles["body"]))
        elif msg.is_retracted and not msg.attachments:
            flowables.append(Paragraph("[Message unsent]", styles["muted_italic"]))

        # Remaining reactions at bottom of card
        remaining: List[Reaction] = []
        for part_idx in sorted(msg.reactions_by_part.keys()):
            if part_idx not in rendered_reaction_parts:
                remaining.extend(msg.reactions_by_part[part_idx])
        if remaining:
            flowables.append(_build_reactions_paragraph(remaining, "Reactions", styles["reactions"], font_bold))

    bg_color = HEX_ME_BG if msg.is_from_me else HEX_OTHER_BG
    accent_color = HEX_ME_BORDER if msg.is_from_me else HEX_OTHER_BORDER

    card = Table([[flowables]], colWidths=[card_width])
    card.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), bg_color),
                ("BOX", (0, 0), (-1, -1), 0.5, HEX_CARD_EDGE),
                ("LINEBEFORE", (0, 0), (0, -1), 3.0, accent_color),
                ("LEFTPADDING", (0, 0), (-1, -1), 11),
                ("RIGHTPADDING", (0, 0), (-1, -1), 11),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    return card


def _build_reactions_paragraph(
    reactions: List[Reaction], prefix: str, style: ParagraphStyle, font_bold: str
) -> Paragraph:
    items: List[str] = []
    for rx in reactions:
        ts_part = f" ({format_short_timestamp(rx.timestamp)})" if rx.timestamp else ""
        items.append(escape(f"{rx.emoji} {rx.label} by {rx.sender_name}{ts_part}"))
    html = (
        f'<font name="{font_bold}" color="#64748B">{escape(prefix)}:</font> '
        + " &middot; ".join(items)
    )
    return Paragraph(html, style)


def _compute_pdf_image_size(
    width_px: int, height_px: int, max_width_pt: float
) -> Tuple[float, float]:
    max_height_pt = MAX_PDF_IMAGE_HEIGHT_IN * inch
    if width_px <= 0 or height_px <= 0:
        return min(max_width_pt, 3.0 * inch), 2.0 * inch
    # Target ~150 DPI for crisp rendering, bounded by card width and max height
    w_pt = min(max_width_pt, max(1.1 * inch, (width_px / 150.0) * inch))
    h_pt = w_pt * (height_px / float(width_px))
    if h_pt > max_height_pt:
        scale = max_height_pt / h_pt
        w_pt *= scale
        h_pt = max_height_pt
    return w_pt, h_pt
