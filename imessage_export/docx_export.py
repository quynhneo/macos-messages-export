"""Styled DOCX exporter for macOS Messages conversations."""

from __future__ import annotations

import io
import os
from datetime import datetime
from typing import List, Optional, Set

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

from .media import prepare_attachment_for_docx
from .models import ExportData, Message, Reaction

# Color palette
COLOR_ME_BG = "EFF6FF"
COLOR_ME_BORDER = "2563EB"
COLOR_ME_NAME = RGBColor(0x1D, 0x4E, 0xD8)

COLOR_OTHER_BG = "F8FAFC"
COLOR_OTHER_BORDER = "64748B"
COLOR_OTHER_NAME = RGBColor(0x0F, 0x17, 0x2A)

COLOR_QUOTE_BG = "F1F5F9"
COLOR_QUOTE_BORDER = "94A3B8"
COLOR_MUTED = RGBColor(0x64, 0x74, 0x8B)
COLOR_BODY = RGBColor(0x1E, 0x29, 0x3B)
COLOR_REACTION = RGBColor(0x33, 0x41, 0x55)
COLOR_DIVIDER = RGBColor(0x47, 0x55, 0x69)

MAX_IMAGE_WIDTH_INCHES = 4.5
MAX_IMAGE_HEIGHT_INCHES = 5.5


def format_timestamp(dt: Optional[datetime]) -> str:
    if dt is None:
        return "Unknown time"
    return dt.strftime("%b %d, %Y, %I:%M %p").replace(" 0", " ")


def format_short_timestamp(dt: Optional[datetime]) -> str:
    if dt is None:
        return ""
    return dt.strftime("%b %d, %I:%M %p").replace(" 0", " ")


def format_date_divider(dt: datetime) -> str:
    return dt.strftime("%A, %B %d, %Y").replace(" 0", " ")


def export_to_docx(
    data: ExportData,
    output_path: str,
    max_image_px: int = 1400,
) -> str:
    """Write `ExportData` to a formatted `.docx` file and return its path."""
    doc = Document()

    # Configure page margins & base font
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Helvetica"
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = COLOR_BODY

    _add_header_block(doc, data)

    if not data.messages:
        p = doc.add_paragraph("No messages found for the selected chat and date range.")
        p.runs[0].italic = True
        p.runs[0].font.color.rgb = COLOR_MUTED
    else:
        last_date_key: Optional[str] = None
        for msg in data.messages:
            if msg.timestamp is not None:
                date_key = msg.timestamp.strftime("%Y-%m-%d")
                if date_key != last_date_key:
                    _add_date_divider(doc, msg.timestamp)
                    last_date_key = date_key
            _add_message_card(doc, msg, max_image_px=max_image_px)

    parent_dir = os.path.dirname(os.path.abspath(output_path))
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)
    doc.save(output_path)
    return output_path


def _add_header_block(doc: Document, data: ExportData) -> None:
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_after = Pt(4)
    title_run = title_p.add_run(f"Messages: {data.title}")
    title_run.bold = True
    title_run.font.size = Pt(18)
    title_run.font.color.rgb = COLOR_OTHER_NAME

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

    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_after = Pt(10)
    for i, line in enumerate(meta_lines):
        run = meta_p.add_run(line + ("\n" if i < len(meta_lines) - 1 else ""))
        run.font.size = Pt(9)
        run.font.color.rgb = COLOR_MUTED

    _set_paragraph_bottom_border(meta_p, "CBD5E1")


def _add_date_divider(doc: Document, dt: datetime) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(f"—  {format_date_divider(dt)}  —")
    run.bold = True
    run.font.size = Pt(9)
    run.font.color.rgb = COLOR_DIVIDER


def _add_message_card(doc: Document, msg: Message, max_image_px: int) -> None:
    """Render one message inside a self-contained single-cell table (`cantSplit`)."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    row = table.rows[0]
    _set_row_cant_split(row)

    cell = row.cells[0]
    cell.width = Inches(7.0)

    bg_hex = COLOR_ME_BG if msg.is_from_me else COLOR_OTHER_BG
    accent_hex = COLOR_ME_BORDER if msg.is_from_me else COLOR_OTHER_BORDER
    _style_card_cell(cell, bg_hex=bg_hex, left_border_hex=accent_hex)

    # 1. Sender + Timestamp + badges
    header_p = cell.paragraphs[0]
    header_p.paragraph_format.space_before = Pt(0)
    header_p.paragraph_format.space_after = Pt(3)

    sender_run = header_p.add_run(msg.sender_name)
    sender_run.bold = True
    sender_run.font.size = Pt(10)
    sender_run.font.color.rgb = COLOR_ME_NAME if msg.is_from_me else COLOR_OTHER_NAME

    ts_run = header_p.add_run(f"   {format_timestamp(msg.timestamp)}")
    ts_run.font.size = Pt(8.5)
    ts_run.font.color.rgb = COLOR_MUTED

    if msg.is_edited:
        ed_run = header_p.add_run("   [Edited]")
        ed_run.italic = True
        ed_run.font.size = Pt(8.5)
        ed_run.font.color.rgb = COLOR_MUTED

    if msg.is_retracted:
        un_run = header_p.add_run("   [Unsent]")
        un_run.italic = True
        un_run.font.size = Pt(8.5)
        un_run.font.color.rgb = COLOR_MUTED

    # 2. Inline quoted reply block
    if msg.quoted_message is not None:
        _add_quote_block(cell, msg)

    # 3. Orphan reaction note (if applicable)
    if msg.orphan_reaction_note:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(msg.orphan_reaction_note)
        run.italic = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = COLOR_MUTED
        _add_spacer_paragraph(doc)
        return

    rendered_reaction_parts: Set[int] = set()
    has_multiple_parts = (len(msg.attachments) > 1) or (
        bool(msg.attachments) and bool(msg.text)
    )

    # 4. Attachments (with per-attachment reactions when multi-part)
    for att in msg.attachments:
        prepared = prepare_attachment_for_docx(att, max_px=max_image_px)
        att_p = cell.add_paragraph()
        att_p.paragraph_format.space_before = Pt(3)
        att_p.paragraph_format.space_after = Pt(2)

        if prepared.is_embedded_image and prepared.image_bytes:
            width_in = _compute_display_width(prepared.width_px, prepared.height_px)
            run = att_p.add_run()
            run.add_picture(io.BytesIO(prepared.image_bytes), width=Inches(width_in))
        else:
            run = att_p.add_run(prepared.label)
            run.italic = True
            run.font.size = Pt(9.5)
            run.font.color.rgb = COLOR_MUTED

        if has_multiple_parts and att.part_index in msg.reactions_by_part:
            part_reactions = msg.reactions_by_part[att.part_index]
            if part_reactions:
                _add_reactions_line(
                    cell,
                    part_reactions,
                    prefix="Reactions to photo" if att.is_image else "Reactions to attachment",
                )
                rendered_reaction_parts.add(att.part_index)

    # 5. Message body text
    if msg.text:
        body_p = cell.add_paragraph()
        body_p.paragraph_format.space_before = Pt(2)
        body_p.paragraph_format.space_after = Pt(2)
        lines = msg.text.splitlines()
        for idx, line in enumerate(lines):
            run = body_p.add_run(line)
            run.font.size = Pt(10)
            run.font.color.rgb = COLOR_BODY
            if idx < len(lines) - 1:
                run.add_break()
    elif msg.is_retracted and not msg.attachments:
        body_p = cell.add_paragraph()
        body_p.paragraph_format.space_before = Pt(2)
        body_p.paragraph_format.space_after = Pt(2)
        run = body_p.add_run("[Message unsent]")
        run.italic = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = COLOR_MUTED

    # 6. Remaining reactions attached directly at bottom of this message card
    remaining_reactions: List[Reaction] = []
    for part_idx in sorted(msg.reactions_by_part.keys()):
        if part_idx not in rendered_reaction_parts:
            remaining_reactions.extend(msg.reactions_by_part[part_idx])

    if remaining_reactions:
        _add_reactions_line(cell, remaining_reactions, prefix="Reactions")

    _add_spacer_paragraph(doc)


def _add_quote_block(cell, msg: Message) -> None:
    q = msg.quoted_message
    assert q is not None
    qp = cell.add_paragraph()
    qp.paragraph_format.left_indent = Inches(0.18)
    qp.paragraph_format.space_before = Pt(2)
    qp.paragraph_format.space_after = Pt(4)
    _set_paragraph_shading(qp, COLOR_QUOTE_BG)
    _set_paragraph_left_border(qp, COLOR_QUOTE_BORDER)

    header_parts = [f"↩ Replying to {q.sender_name}"]
    if q.timestamp is not None:
        header_parts.append(f"({format_timestamp(q.timestamp)})")
    h_run = qp.add_run(" ".join(header_parts) + ":\n")
    h_run.bold = True
    h_run.font.size = Pt(8.5)
    h_run.font.color.rgb = COLOR_MUTED

    preview_run = qp.add_run(q.preview_text())
    preview_run.italic = True
    preview_run.font.size = Pt(9)
    preview_run.font.color.rgb = COLOR_MUTED


def _add_reactions_line(cell, reactions: List[Reaction], prefix: str = "Reactions") -> None:
    rp = cell.add_paragraph()
    rp.paragraph_format.space_before = Pt(3)
    rp.paragraph_format.space_after = Pt(0)

    prefix_run = rp.add_run(f"{prefix}: ")
    prefix_run.bold = True
    prefix_run.font.size = Pt(8.5)
    prefix_run.font.color.rgb = COLOR_MUTED

    formatted_items: List[str] = []
    for rx in reactions:
        ts_part = f" ({format_short_timestamp(rx.timestamp)})" if rx.timestamp else ""
        formatted_items.append(f"{rx.emoji} {rx.label} by {rx.sender_name}{ts_part}")

    body_run = rp.add_run("  ·  ".join(formatted_items))
    body_run.font.size = Pt(8.5)
    body_run.font.color.rgb = COLOR_REACTION


def _add_spacer_paragraph(doc: Document) -> None:
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = Pt(2)


def _compute_display_width(width_px: int, height_px: int) -> float:
    if width_px <= 0 or height_px <= 0:
        return MAX_IMAGE_WIDTH_INCHES
    # Base display width assuming ~150 DPI for crisp print/screen viewing, capped at MAX_IMAGE_WIDTH_INCHES
    width_in = min(MAX_IMAGE_WIDTH_INCHES, max(1.2, width_px / 150.0))
    height_in = width_in * (height_px / float(width_px))
    if height_in > MAX_IMAGE_HEIGHT_INCHES:
        width_in = MAX_IMAGE_HEIGHT_INCHES * (width_px / float(height_px))
    return max(0.8, width_in)


# --- Low-level OOXML styling helpers ---

def _set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _style_card_cell(cell, bg_hex: str, left_border_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_hex}"/>'))
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            f'  <w:left w:val="single" w:sz="18" w:space="0" w:color="{left_border_hex}"/>'
            f"</w:tcBorders>"
        )
    )
    tcPr.append(
        parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            f'  <w:top w:w="100" w:type="dxa"/>'
            f'  <w:bottom w:w="100" w:type="dxa"/>'
            f'  <w:left w:w="150" w:type="dxa"/>'
            f'  <w:right w:w="140" w:type="dxa"/>'
            f"</w:tcMar>"
        )
    )


def _set_paragraph_shading(paragraph, fill_hex: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def _set_paragraph_left_border(paragraph, color_hex: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'  <w:left w:val="single" w:sz="12" w:space="6" w:color="{color_hex}"/>'
            f"</w:pBdr>"
        )
    )


def _set_paragraph_bottom_border(paragraph, color_hex: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'  <w:bottom w:val="single" w:sz="6" w:space="6" w:color="{color_hex}"/>'
            f"</w:pBdr>"
        )
    )
