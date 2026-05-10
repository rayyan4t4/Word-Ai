"""
Document Operations Module
Applies AI-generated operations to Word documents using python-docx
Supports rich formatting: fonts, colors, spacing, shading, borders, alignment
"""

import io
import re
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy


# ── Helpers ───────────────────────────────────────────────────────────────────

def _hex_to_rgb(hex_color: str):
    """Convert hex color string (e.g. '2E4057') to RGBColor."""
    hex_color = hex_color.lstrip("#")
    if len(hex_color) != 6:
        return None
    try:
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        return RGBColor(r, g, b)
    except ValueError:
        return None


def _set_run_style(run, fmt: dict):
    """Apply formatting dict to a run."""
    if fmt.get("bold") is not None:
        run.bold = fmt["bold"]
    if fmt.get("italic") is not None:
        run.italic = fmt["italic"]
    if fmt.get("underline") is not None:
        run.underline = fmt["underline"]
    if fmt.get("font_name"):
        run.font.name = fmt["font_name"]
    if fmt.get("font_size"):
        run.font.size = Pt(float(fmt["font_size"]))
    if fmt.get("color"):
        rgb = _hex_to_rgb(str(fmt["color"]))
        if rgb:
            run.font.color.rgb = rgb
    if fmt.get("all_caps"):
        run.font.all_caps = fmt["all_caps"]


def _set_paragraph_spacing(para, fmt: dict):
    """Apply spacing / alignment to a paragraph."""
    alignment = str(fmt.get("alignment", "")).lower()
    if alignment == "center":
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "right":
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "justify":
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif alignment == "left":
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    pPr = para._p.get_or_add_pPr()

    if fmt.get("space_before") is not None:
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:before"), str(int(Pt(float(fmt["space_before"])).twips)))

    if fmt.get("space_after") is not None:
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:after"), str(int(Pt(float(fmt["space_after"])).twips)))

    if fmt.get("line_spacing") is not None:
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        # line spacing in twips (240 = single, 360 = 1.5x, 480 = double)
        lines = int(float(fmt["line_spacing"]) * 240)
        spacing.set(qn("w:line"), str(lines))
        spacing.set(qn("w:lineRule"), "auto")


def _set_paragraph_shading(para, fill_color: str):
    """Set paragraph background / shading color."""
    pPr = para._p.get_or_add_pPr()
    shd = pPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        pPr.insert(0, shd)
    hex_color = fill_color.lstrip("#").upper()
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)


def _set_paragraph_border(para, border_color: str = "2E4057", border_size: int = 12):
    """Add a left border to a paragraph (quote / highlight bar style)."""
    pPr = para._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(border_size))
    left.set(qn("w:space"), "4")
    left.set(qn("w:color"), border_color.lstrip("#").upper())
    pBdr.append(left)


def _set_paragraph_indent(para, left_pt: float = 0, right_pt: float = 0):
    """Set left/right indent on a paragraph."""
    pPr = para._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    if left_pt:
        ind.set(qn("w:left"), str(int(Pt(left_pt).twips)))
    if right_pt:
        ind.set(qn("w:right"), str(int(Pt(right_pt).twips)))


def _remove_paragraph(para):
    """Remove a paragraph element from its parent."""
    p = para._element
    p.getparent().remove(p)


# ── Public API ────────────────────────────────────────────────────────────────

def apply_operation(doc_bytes: bytes, operation: dict) -> bytes:
    """Apply a single operation to a document and return modified bytes."""
    doc = Document(io.BytesIO(doc_bytes))
    _dispatch(doc, operation)
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()


def apply_operations(doc_bytes: bytes, operations: list) -> bytes:
    """Apply multiple operations to a document."""
    doc = Document(io.BytesIO(doc_bytes))
    for operation in operations:
        try:
            _dispatch(doc, operation)
        except Exception as e:
            print(f"Warning: Failed to apply operation {operation.get('type')}: {e}")
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()


def analyze_document(doc_bytes: bytes) -> dict:
    """Analyze a document and return structured information."""
    doc = Document(io.BytesIO(doc_bytes))

    paragraphs = []
    for i, para in enumerate(doc.paragraphs):
        if para.text.strip():
            paragraphs.append({
                "index": i,
                "text": para.text[:200],
                "style": para.style.name,
            })

    tables = []
    for i, table in enumerate(doc.tables):
        table_data = {
            "index": i,
            "rows": len(table.rows),
            "cols": len(table.columns),
            "preview": [],
        }
        for row in table.rows[:3]:
            table_data["preview"].append([cell.text[:50] for cell in row.cells])
        tables.append(table_data)

    word_count = sum(len(p.text.split()) for p in doc.paragraphs)

    return {
        "paragraph_count": len(doc.paragraphs),
        "non_empty_paragraphs": len(paragraphs),
        "table_count": len(doc.tables),
        "word_count": word_count,
        "paragraphs": paragraphs[:20],
        "tables": tables,
    }


# ── Dispatcher ────────────────────────────────────────────────────────────────

def _dispatch(doc: Document, operation: dict):
    handlers = {
        "clear_document":      _clear_document,
        "insert_paragraph":    _insert_paragraph,
        "insert_heading":      _insert_heading,
        "replace_text":        _replace_text,
        "insert_table":        _insert_table,
        "insert_list":         _insert_list,
        "format_text":         _format_text,
        "format_paragraph":    _format_paragraph,
        "insert_page_break":   _insert_page_break,
        "delete_paragraph":    _delete_paragraph,
        "set_document_style":  _set_document_style,
        "insert_divider":      _insert_divider,
        "insert_styled_block": _insert_styled_block,
    }
    op_type = operation.get("type", "")
    handler = handlers.get(op_type)
    if handler:
        handler(doc, operation)
    else:
        raise ValueError(f"Unknown operation type: {op_type}")


# ── Operation Handlers ────────────────────────────────────────────────────────


def _clear_document(doc: Document, op: dict):
    """
    Remove all body content from the document so the AI can write from scratch.
    Preserves styles and section settings.
    """
    from docx.oxml.ns import qn as _qn
    body = doc.element.body
    # Collect all child elements except the final sectPr (section properties)
    children = list(body)
    sect_pr = body.find(_qn("w:sectPr"))
    for child in children:
        if child is sect_pr:
            continue
        body.remove(child)
    # Ensure at least one empty paragraph so the document is valid
    doc.add_paragraph()


def _insert_paragraph(doc: Document, op: dict):
    text = op.get("text", "")
    style = op.get("style", "Normal")

    try:
        para = doc.add_paragraph(style=style)
    except KeyError:
        para = doc.add_paragraph()

    # Support inline formatting segments: [{"text": "...", "bold": true, "color": "..."}]
    segments = op.get("segments", None)
    if segments:
        for seg in segments:
            run = para.add_run(seg.get("text", ""))
            _set_run_style(run, seg)
    else:
        run = para.add_run(text)
        # Apply run-level formatting from op
        _set_run_style(run, op)

    _set_paragraph_spacing(para, op)

    if op.get("shading"):
        _set_paragraph_shading(para, op["shading"])
    if op.get("left_border"):
        _set_paragraph_border(para, op.get("border_color", "2E4057"), op.get("border_size", 12))
    if op.get("indent_left"):
        _set_paragraph_indent(para, left_pt=float(op["indent_left"]))

    return para


def _insert_heading(doc: Document, op: dict):
    text = op.get("text", "")
    level = max(1, min(9, int(op.get("level", 1))))

    # add_heading adds text automatically; we override formatting after
    para = doc.add_heading("", level=level)
    run = para.add_run(text)

    # Apply run-level overrides (color, size, font, caps, bold)
    fmt = {k: op[k] for k in ("color", "font_size", "font_name", "bold", "all_caps") if k in op}
    _set_run_style(run, fmt)

    _set_paragraph_spacing(para, op)

    if op.get("shading"):
        _set_paragraph_shading(para, op["shading"])
    if op.get("left_border"):
        _set_paragraph_border(para, op.get("border_color", "2E4057"), op.get("border_size", 12))

    return para


def _replace_text(doc: Document, op: dict):
    find = op.get("find", "")
    replace_str = op.get("replace", "")
    if not find:
        return

    for para in doc.paragraphs:
        if find in para.text:
            for run in para.runs:
                if find in run.text:
                    run.text = run.text.replace(find, replace_str)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        if find in run.text:
                            run.text = run.text.replace(find, replace_str)


def _insert_table(doc: Document, op: dict):
    headers = op.get("headers", [])
    rows_data = op.get("rows", [])
    style = op.get("style", "Table Grid")
    header_color = op.get("header_color", None)   # hex e.g. "2E4057"
    header_text_color = op.get("header_text_color", "FFFFFF")

    if not headers and not rows_data:
        return

    num_cols = len(headers) if headers else (len(rows_data[0]) if rows_data else 1)
    num_rows = (1 if headers else 0) + len(rows_data)

    table = doc.add_table(rows=num_rows, cols=num_cols)
    try:
        table.style = style
    except KeyError:
        try:
            table.style = "Table Grid"
        except KeyError:
            pass

    row_idx = 0
    if headers:
        hdr_row = table.rows[row_idx]
        for col_idx, header in enumerate(headers):
            if col_idx < len(hdr_row.cells):
                cell = hdr_row.cells[col_idx]
                cell.text = ""
                para = cell.paragraphs[0]
                run = para.add_run(str(header))
                run.bold = True
                if header_text_color:
                    rgb = _hex_to_rgb(header_text_color)
                    if rgb:
                        run.font.color.rgb = rgb
                if header_color:
                    # Set cell shading
                    tc = cell._tc
                    tcPr = tc.get_or_add_tcPr()
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), header_color.lstrip("#").upper())
                    tcPr.append(shd)
        row_idx += 1

    for row_data in rows_data:
        if row_idx < len(table.rows):
            row = table.rows[row_idx]
            for col_idx, cell_text in enumerate(row_data):
                if col_idx < len(row.cells):
                    row.cells[col_idx].text = str(cell_text)
            row_idx += 1


def _insert_list(doc: Document, op: dict):
    items = op.get("items", [])
    list_type = op.get("list_type", "bullet").lower()
    style_name = "List Bullet" if list_type == "bullet" else "List Number"
    color = op.get("color", None)
    font_size = op.get("font_size", None)

    for item in items:
        try:
            para = doc.add_paragraph(style=style_name)
        except KeyError:
            para = doc.add_paragraph()
        run = para.add_run(str(item))
        if color:
            rgb = _hex_to_rgb(color)
            if rgb:
                run.font.color.rgb = rgb
        if font_size:
            run.font.size = Pt(float(font_size))


def _format_text(doc: Document, op: dict):
    """Format runs containing specific text."""
    find = op.get("find", "")
    if not find:
        return

    for para in doc.paragraphs:
        for run in para.runs:
            if find in run.text:
                _set_run_style(run, op)


def _format_paragraph(doc: Document, op: dict):
    """
    Format an entire paragraph matched by index or by containing text.
    Supports shading, border, alignment, spacing, run-level formatting.
    Uses case-insensitive partial matching so freshly inserted paragraphs are found.
    """
    find = op.get("find", None)
    index = op.get("index", None)

    matched = []
    if find is not None:
        find_lower = find.lower()
        for para in doc.paragraphs:
            if find_lower in para.text.lower():
                matched.append(para)
    elif index is not None:
        if 0 <= index < len(doc.paragraphs):
            matched.append(doc.paragraphs[index])

    for para in matched:
        _set_paragraph_spacing(para, op)  # also applies alignment
        if op.get("shading"):
            _set_paragraph_shading(para, op["shading"])
        if op.get("left_border"):
            _set_paragraph_border(para, op.get("border_color", "2E4057"), op.get("border_size", 12))
        if op.get("indent_left"):
            _set_paragraph_indent(para, left_pt=float(op["indent_left"]))
        # Apply run-level formatting to all runs in the paragraph
        run_fmt = {k: op[k] for k in ("bold", "italic", "underline", "color",
                                        "font_name", "font_size", "all_caps") if k in op}
        if run_fmt:
            for run in para.runs:
                _set_run_style(run, run_fmt)


def _insert_page_break(doc: Document, op: dict):
    doc.add_page_break()


def _delete_paragraph(doc: Document, op: dict):
    index = op.get("index", None)
    find = op.get("find", None)

    if index is not None:
        if 0 <= index < len(doc.paragraphs):
            _remove_paragraph(doc.paragraphs[index])
    elif find:
        for para in doc.paragraphs:
            if find in para.text:
                _remove_paragraph(para)
                break


def _set_document_style(doc: Document, op: dict):
    """
    Apply global document-wide style changes:
    - margins, default font, default size
    """
    from docx.oxml.ns import qn
    sections = doc.sections
    for section in sections:
        if op.get("margin_top") is not None:
            section.top_margin = Cm(float(op["margin_top"]))
        if op.get("margin_bottom") is not None:
            section.bottom_margin = Cm(float(op["margin_bottom"]))
        if op.get("margin_left") is not None:
            section.left_margin = Cm(float(op["margin_left"]))
        if op.get("margin_right") is not None:
            section.right_margin = Cm(float(op["margin_right"]))

    # Default font via document settings
    if op.get("default_font") or op.get("default_size"):
        rPrDefault = doc.styles["Normal"].element.get_or_add_rPr()
        if op.get("default_font"):
            rFonts = OxmlElement("w:rFonts")
            rFonts.set(qn("w:ascii"), op["default_font"])
            rFonts.set(qn("w:hAnsi"), op["default_font"])
            rPrDefault.insert(0, rFonts)
        if op.get("default_size"):
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), str(int(float(op["default_size"]) * 2)))
            szCs = OxmlElement("w:szCs")
            szCs.set(qn("w:val"), str(int(float(op["default_size"]) * 2)))
            rPrDefault.append(sz)
            rPrDefault.append(szCs)


def _insert_divider(doc: Document, op: dict):
    """
    Insert a horizontal rule / divider paragraph.
    Uses a paragraph with a bottom border to simulate an HR.
    """
    para = doc.add_paragraph()
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    color = op.get("color", "2E4057").lstrip("#").upper()
    size = op.get("size", 6)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)
    # Spacing
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "120")
    spacing.set(qn("w:after"), "120")
    pPr.append(spacing)


def _insert_styled_block(doc: Document, op: dict):
    """
    Insert a styled block: title + body paragraph with shading and border.
    Useful for callout boxes, info boxes, section highlights.
    """
    title = op.get("title", "")
    body = op.get("body", "")
    bg_color = op.get("bg_color", "EBF4FA")
    border_color = op.get("border_color", "2E4057")
    title_color = op.get("title_color", "2E4057")
    text_color = op.get("text_color", "333333")

    if title:
        para = doc.add_paragraph()
        run = para.add_run(title)
        run.bold = True
        run.font.size = Pt(12)
        rgb = _hex_to_rgb(title_color)
        if rgb:
            run.font.color.rgb = rgb
        _set_paragraph_shading(para, bg_color)
        _set_paragraph_border(para, border_color, 18)
        _set_paragraph_indent(para, left_pt=6)

    if body:
        para = doc.add_paragraph()
        run = para.add_run(body)
        run.font.size = Pt(10.5)
        rgb = _hex_to_rgb(text_color)
        if rgb:
            run.font.color.rgb = rgb
        _set_paragraph_shading(para, bg_color)
        _set_paragraph_indent(para, left_pt=10)
        pPr = para._p.get_or_add_pPr()
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:after"), "160")
        pPr.append(spacing)
