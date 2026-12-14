"""Low-level OOXML helpers for typography, fixed tables, pagination, columns, and deterministic ZIP output."""

from __future__ import annotations

import io
import zipfile
from datetime import datetime
from typing import Literal

from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.section import Section as DocxSection
from docx.shared import Pt
from docx.table import Table, _Cell, _Row
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from exam_compiler.presets import (
    LINE_SPACING_INDIC,
    LINE_SPACING_LATIN,
    FontPreset,
)

ScriptType = Literal["kannada", "hindi", "latin"]

_FIXED_ZIP_DATE = (2025, 1, 1, 0, 0, 0)
_FIXED_DOC_TIMESTAMP = datetime(2025, 1, 1, 0, 0, 0)

_THEME_FONT_ATTRS = (
    qn("w:asciiTheme"),
    qn("w:hAnsiTheme"),
    qn("w:cstheme"),
    qn("w:eastAsiaTheme"),
)

_RPR_ORDER = (
    "w:rStyle",
    "w:rFonts",
    "w:b",
    "w:bCs",
    "w:i",
    "w:iCs",
    "w:sz",
    "w:szCs",
    "w:lang",
)

_TBLPR_ORDER = (
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
)

_TCPR_ORDER = (
    "w:cnfStyle",
    "w:tcW",
    "w:gridSpan",
    "w:hMerge",
    "w:vMerge",
    "w:tcBorders",
    "w:shd",
    "w:noWrap",
    "w:tcMar",
    "w:textDirection",
    "w:tcFitText",
    "w:vAlign",
)

_PPR_ORDER = (
    "w:pStyle",
    "w:keepNext",
    "w:keepLines",
    "w:pageBreakBefore",
    "w:pBdr",
    "w:shd",
    "w:spacing",
    "w:ind",
    "w:jc",
    "w:rPr",
    "w:sectPr",
)


def has_devanagari(text: str) -> bool:
    """Return True if text contains any Devanagari character (U+0900..U+097F)."""
    return any("\u0900" <= ch <= "\u097f" for ch in text)


def has_kannada(text: str) -> bool:
    """Return True if text contains any Kannada character (U+0C80..U+0CFF)."""
    return any("\u0c80" <= ch <= "\u0cff" for ch in text)


def has_indic(text: str) -> bool:
    """Return True if text contains Kannada or Devanagari characters."""
    return has_kannada(text) or has_devanagari(text)


def _char_script_class(ch: str) -> ScriptType | None:
    if "\u0c80" <= ch <= "\u0cff":
        return "kannada"
    if "\u0900" <= ch <= "\u097f":
        return "hindi"
    if ("A" <= ch <= "Z") or ("a" <= ch <= "z"):
        return "latin"
    return None


def split_by_indic_script(text: str) -> list[tuple[str, ScriptType]]:
    """Split text into clean script segments (latin, kannada, hindi) for accurate w:cs/w:lang tagging."""
    if not text:
        return []

    has_kn = has_kannada(text)
    has_hi = has_devanagari(text)

    if not has_kn and not has_hi:
        return [(text, "latin")]

    has_ascii_alpha = any(("A" <= ch <= "Z") or ("a" <= ch <= "z") for ch in text)
    if has_kn and not has_hi and not has_ascii_alpha:
        return [(text, "kannada")]
    if has_hi and not has_kn and not has_ascii_alpha:
        return [(text, "hindi")]

    # Mixed scripts (Latin + Indic and/or Kannada + Hindi): segment cleanly per script.
    segments: list[tuple[str, ScriptType]] = []
    buf: list[str] = []
    current_script: ScriptType | None = None

    for ch in text:
        ch_script = _char_script_class(ch)
        if ch_script is None:
            buf.append(ch)
            continue

        if current_script is None:
            current_script = ch_script
            buf.append(ch)
        elif ch_script == current_script:
            buf.append(ch)
        else:
            segments.append(("".join(buf), current_script))
            buf.clear()
            current_script = ch_script
            buf.append(ch)

    if buf:
        segments.append(("".join(buf), current_script or "latin"))

    return segments


def _get_or_add_child(parent: OxmlElement, tag: str) -> OxmlElement:
    child = parent.find(qn(tag))
    if child is None:
        child = OxmlElement(tag)
        parent.append(child)
    return child


def _upsert_ordered_child(
    parent: OxmlElement,
    tag: str,
    order_list: tuple[str, ...],
) -> OxmlElement:
    """Get or create child element and place it according to WordprocessingML schema order."""
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
    else:
        parent.remove(el)

    order_map = {qn(t): idx for idx, t in enumerate(order_list)}
    target_idx = order_map.get(qn(tag), len(order_list))

    for child in list(parent):
        child_idx = order_map.get(child.tag)
        if child_idx is not None and child_idx > target_idx:
            child.addprevious(el)
            return el

    parent.append(el)
    return el


def _remove_children(parent: OxmlElement, tag: str) -> None:
    for child in list(parent.findall(qn(tag))):
        parent.remove(child)


def apply_run_font(
    run: Run,
    latin_font: str,
    indic_font: str,
    size_pt: int | float,
    bold: bool = False,
    italic: bool = False,
    bidi_lang: str | None = None,
    hint_cs: bool = False,
) -> None:
    """Explicitly configure w:rFonts (ascii, hAnsi, cs, hint), w:b/w:bCs, w:sz/w:szCs, and w:lang."""
    rPr = run._r.get_or_add_rPr()

    rFonts = _upsert_ordered_child(rPr, "w:rFonts", _RPR_ORDER)
    for theme_attr in _THEME_FONT_ATTRS:
        if theme_attr in rFonts.attrib:
            del rFonts.attrib[theme_attr]

    rFonts.set(qn("w:ascii"), latin_font)
    rFonts.set(qn("w:hAnsi"), latin_font)
    rFonts.set(qn("w:cs"), indic_font)
    if hint_cs:
        rFonts.set(qn("w:hint"), "cs")
    elif qn("w:hint") in rFonts.attrib:
        del rFonts.attrib[qn("w:hint")]

    if bold:
        b = _upsert_ordered_child(rPr, "w:b", _RPR_ORDER)
        if qn("w:val") in b.attrib:
            del b.attrib[qn("w:val")]
        bCs = _upsert_ordered_child(rPr, "w:bCs", _RPR_ORDER)
        if qn("w:val") in bCs.attrib:
            del bCs.attrib[qn("w:val")]
    else:
        _remove_children(rPr, "w:b")
        _remove_children(rPr, "w:bCs")

    if italic:
        i_el = _upsert_ordered_child(rPr, "w:i", _RPR_ORDER)
        if qn("w:val") in i_el.attrib:
            del i_el.attrib[qn("w:val")]
        iCs = _upsert_ordered_child(rPr, "w:iCs", _RPR_ORDER)
        if qn("w:val") in iCs.attrib:
            del iCs.attrib[qn("w:val")]
    else:
        _remove_children(rPr, "w:i")
        _remove_children(rPr, "w:iCs")

    half_pts = str(int(round(size_pt * 2)))
    sz = _upsert_ordered_child(rPr, "w:sz", _RPR_ORDER)
    sz.set(qn("w:val"), half_pts)
    szCs = _upsert_ordered_child(rPr, "w:szCs", _RPR_ORDER)
    szCs.set(qn("w:val"), half_pts)

    lang = _upsert_ordered_child(rPr, "w:lang", _RPR_ORDER)
    lang.set(qn("w:val"), "en-IN")
    if bidi_lang:
        lang.set(qn("w:bidi"), bidi_lang)
    elif qn("w:bidi") in lang.attrib:
        del lang.attrib[qn("w:bidi")]


def add_formatted_runs(
    paragraph: Paragraph,
    text: str,
    font_preset: FontPreset,
    size_pt: int | float,
    bold: bool = False,
    italic: bool = False,
) -> list[Run]:
    """Add script-aware runs to a paragraph and set Indic-safe line spacing."""
    runs: list[Run] = []
    for segment, script in split_by_indic_script(text):
        if script == "kannada":
            indic_font = font_preset.kannada
            bidi_lang: str | None = "kn-IN"
            hint_cs = True
        elif script == "hindi":
            indic_font = font_preset.hindi
            bidi_lang = "hi-IN"
            hint_cs = True
        else:
            indic_font = font_preset.latin
            bidi_lang = None
            hint_cs = False

        run = paragraph.add_run(segment)
        apply_run_font(
            run,
            latin_font=font_preset.latin,
            indic_font=indic_font,
            size_pt=size_pt,
            bold=bold,
            italic=italic,
            bidi_lang=bidi_lang,
            hint_cs=hint_cs,
        )
        runs.append(run)

    paragraph.paragraph_format.line_spacing = (
        LINE_SPACING_INDIC if has_indic(paragraph.text) else LINE_SPACING_LATIN
    )
    return runs


def collapse_paragraph(
    paragraph: Paragraph,
    height_pt: float = 1.0,
    space_after_pt: float = 0.0,
) -> None:
    """Collapse an empty/spacer/break paragraph to exact minimal height in Word."""
    pPr = paragraph._p.get_or_add_pPr()

    spacing = _upsert_ordered_child(pPr, "w:spacing", _PPR_ORDER)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), str(int(round(space_after_pt * 20))))
    spacing.set(qn("w:line"), str(int(round(height_pt * 20))))
    spacing.set(qn("w:lineRule"), "exact")

    half_pts = str(max(2, int(round(height_pt * 2))))
    p_rPr = _upsert_ordered_child(pPr, "w:rPr", _PPR_ORDER)
    sz = _upsert_ordered_child(p_rPr, "w:sz", _RPR_ORDER)
    sz.set(qn("w:val"), half_pts)
    szCs = _upsert_ordered_child(p_rPr, "w:szCs", _RPR_ORDER)
    szCs.set(qn("w:val"), half_pts)

    for run in paragraph.runs:
        rPr = run._r.get_or_add_rPr()
        r_sz = _upsert_ordered_child(rPr, "w:sz", _RPR_ORDER)
        r_sz.set(qn("w:val"), half_pts)
        r_szCs = _upsert_ordered_child(rPr, "w:szCs", _RPR_ORDER)
        r_szCs.set(qn("w:val"), half_pts)


def set_cell_width(cell: _Cell, width_twips: int) -> None:
    """Set explicit w:tcW in dxa (twips) on a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = _upsert_ordered_child(tcPr, "w:tcW", _TCPR_ORDER)
    tcW.set(qn("w:w"), str(width_twips))
    tcW.set(qn("w:type"), "dxa")


def set_table_fixed_layout(table: Table, col_widths_twips: list[int]) -> None:
    """Enforce w:tblLayout w:type='fixed', explicit w:tblGrid, and explicit w:tcW per cell."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    total_width = sum(col_widths_twips)

    tblW = _upsert_ordered_child(tblPr, "w:tblW", _TBLPR_ORDER)
    tblW.set(qn("w:w"), str(total_width))
    tblW.set(qn("w:type"), "dxa")

    tblInd = _upsert_ordered_child(tblPr, "w:tblInd", _TBLPR_ORDER)
    tblInd.set(qn("w:w"), "0")
    tblInd.set(qn("w:type"), "dxa")

    tblLayout = _upsert_ordered_child(tblPr, "w:tblLayout", _TBLPR_ORDER)
    tblLayout.set(qn("w:type"), "fixed")

    # Populate w:tblGrid with exact w:gridCol widths
    tblGrid = table._tbl.find(qn("w:tblGrid"))
    if tblGrid is None:
        tblGrid = OxmlElement("w:tblGrid")
        tblPr.addnext(tblGrid)
    else:
        for existing in list(tblGrid):
            tblGrid.remove(existing)

    for w in col_widths_twips:
        gridCol = OxmlElement("w:gridCol")
        gridCol.set(qn("w:w"), str(w))
        tblGrid.append(gridCol)

    # Set w:tcW on every cell of every row, respecting w:gridSpan if present
    for row in table.rows:
        col_idx = 0
        for tc in row._tr.tc_lst:
            tcPr = tc.get_or_add_tcPr()
            grid_span_el = tcPr.find(qn("w:gridSpan"))
            span = int(grid_span_el.get(qn("w:val"), "1")) if grid_span_el is not None else 1
            cell_w = sum(col_widths_twips[col_idx : col_idx + span])
            tcW = _upsert_ordered_child(tcPr, "w:tcW", _TCPR_ORDER)
            tcW.set(qn("w:w"), str(cell_w))
            tcW.set(qn("w:type"), "dxa")
            col_idx += span


def set_table_cell_margins(
    table: Table,
    top: int = 30,
    bottom: int = 30,
    left: int = 30,
    right: int = 30,
) -> None:
    """Set table-level w:tblPr/w:tblCellMar in dxa so Word's 108-twip default never applies."""
    tblPr = table._tbl.tblPr
    tblCellMar = _upsert_ordered_child(tblPr, "w:tblCellMar", _TBLPR_ORDER)
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = _get_or_add_child(tblCellMar, f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_table_custom_borders(
    table: Table,
    borders: dict[str, dict[str, str]],
) -> None:
    """Set explicit borders on w:tblPr/w:tblBorders from a side->attrs mapping."""
    tblPr = table._tbl.tblPr
    tblBorders = _upsert_ordered_child(tblPr, "w:tblBorders", _TBLPR_ORDER)
    for existing in list(tblBorders):
        tblBorders.remove(existing)

    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        spec = borders.get(side, {"val": "none", "sz": "0", "color": "auto"})
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), spec.get("val", "none"))
        el.set(qn("w:sz"), spec.get("sz", "0"))
        el.set(qn("w:space"), spec.get("space", "0"))
        el.set(qn("w:color"), spec.get("color", "auto"))
        tblBorders.append(el)


def set_table_borders(
    table: Table,
    val: str = "none",
    sz: str = "0",
    color: str = "auto",
) -> None:
    """Set uniform border style on all 6 sides of a table."""
    spec = {"val": val, "sz": sz, "space": "0", "color": color}
    set_table_custom_borders(
        table,
        {
            side: spec
            for side in ("top", "left", "bottom", "right", "insideH", "insideV")
        },
    )


def set_cell_margins(
    cell: _Cell,
    top: int = 30,
    bottom: int = 30,
    left: int = 40,
    right: int = 40,
) -> None:
    """Set w:tcMar padding in twips (dxa) on a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = _upsert_ordered_child(tcPr, "w:tcMar", _TCPR_ORDER)
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = _get_or_add_child(tcMar, f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_cell_shading(cell: _Cell, fill_hex: str) -> None:
    """Apply solid background fill shading to a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = _upsert_ordered_child(tcPr, "w:shd", _TCPR_ORDER)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)


def set_cell_vertical_alignment(cell: _Cell, val: str = "top") -> None:
    """Set vertical alignment (top, center, bottom) on a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = _upsert_ordered_child(tcPr, "w:vAlign", _TCPR_ORDER)
    vAlign.set(qn("w:val"), val)


def set_row_cant_split(row: _Row) -> None:
    """Ensure <w:cantSplit/> is present on w:trPr so the row never splits across pages."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def ensure_cell_trailing_paragraph(cell: _Cell) -> None:
    """Ensure a cell's XML ends with a collapsed 1pt <w:p> so no phantom whitespace appears after nested tables."""
    children = list(cell._tc)
    if children and children[-1].tag == qn("w:p"):
        p = cell.paragraphs[-1]
    else:
        p = cell.add_paragraph()
    collapse_paragraph(p, height_pt=1.0, space_after_pt=0.0)


def set_paragraph_borders(
    paragraph: Paragraph,
    top: dict[str, str] | None = None,
    bottom: dict[str, str] | None = None,
) -> None:
    """Set w:pPr/w:pBdr top and/or bottom borders on a paragraph."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = _upsert_ordered_child(pPr, "w:pBdr", _PPR_ORDER)
    for existing in list(pBdr):
        pBdr.remove(existing)

    for side, spec in (("top", top), ("bottom", bottom)):
        if spec is None:
            continue
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), spec.get("val", "single"))
        el.set(qn("w:sz"), spec.get("sz", "6"))
        el.set(qn("w:space"), spec.get("space", "4"))
        el.set(qn("w:color"), spec.get("color", "000000"))
        pBdr.append(el)


def set_paragraph_shading(paragraph: Paragraph, fill_hex: str) -> None:
    """Apply background shading to a paragraph."""
    pPr = paragraph._p.get_or_add_pPr()
    shd = _upsert_ordered_child(pPr, "w:shd", _PPR_ORDER)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)


def set_section_columns(
    section: DocxSection,
    num_cols: int,
    space_twips: int = 360,
    sep: bool = False,
) -> None:
    """Configure w:cols on a section's w:sectPr in valid OOXML child order."""
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        pgMar = sectPr.find(qn("w:pgMar"))
        if pgMar is not None:
            pgMar.addnext(cols)
        else:
            sectPr.append(cols)

    cols.set(qn("w:num"), str(num_cols))
    cols.set(qn("w:space"), str(space_twips))
    cols.set(qn("w:equalWidth"), "1")
    if sep:
        cols.set(qn("w:sep"), "1")
    elif qn("w:sep") in cols.attrib:
        del cols.attrib[qn("w:sep")]


def enable_update_fields_on_open(doc: DocxDocument) -> None:
    """Add <w:updateFields w:val='true'/> to word/settings.xml so Page X of Y updates on open."""
    settings_el = doc.settings.element
    update_fields = settings_el.find(qn("w:updateFields"))
    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        compat = settings_el.find(qn("w:compat"))
        if compat is not None:
            compat.addprevious(update_fields)
        else:
            settings_el.append(update_fields)
    update_fields.set(qn("w:val"), "true")


def _append_field_runs(
    paragraph: Paragraph,
    field_name: str,
    font_preset: FontPreset,
    size_pt: int | float,
) -> None:
    """Append a Word complex field (begin, instrText, separate, placeholder, end)."""
    r_begin = paragraph.add_run()
    apply_run_font(r_begin, font_preset.latin, font_preset.latin, size_pt)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    fld_begin.set(qn("w:dirty"), "true")
    r_begin._r.append(fld_begin)

    r_instr = paragraph.add_run()
    apply_run_font(r_instr, font_preset.latin, font_preset.latin, size_pt)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_name} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    apply_run_font(r_sep, font_preset.latin, font_preset.latin, size_pt)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    r_val = paragraph.add_run("1")
    apply_run_font(r_val, font_preset.latin, font_preset.latin, size_pt)

    r_end = paragraph.add_run()
    apply_run_font(r_end, font_preset.latin, font_preset.latin, size_pt)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def add_page_number_footer(
    section: DocxSection,
    font_preset: FontPreset,
    size_pt: int = 9,
) -> None:
    """Add centered 'Page X of Y' dynamic footer to a section."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)

    r_page = p.add_run("Page ")
    apply_run_font(r_page, font_preset.latin, font_preset.latin, size_pt)

    _append_field_runs(p, "PAGE", font_preset, size_pt)

    r_of = p.add_run(" of ")
    apply_run_font(r_of, font_preset.latin, font_preset.latin, size_pt)

    _append_field_runs(p, "NUMPAGES", font_preset, size_pt)


def serialize_deterministic_docx(doc: DocxDocument) -> bytes:
    """Serialize a python-docx Document into byte-for-byte deterministic .docx bytes."""
    props = doc.core_properties
    props.author = "exam_compiler"
    props.last_modified_by = "exam_compiler"
    props.created = _FIXED_DOC_TIMESTAMP
    props.modified = _FIXED_DOC_TIMESTAMP
    props.revision = 1

    raw_buf = io.BytesIO()
    doc.save(raw_buf)
    raw_buf.seek(0)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(raw_buf, "r") as zin, zipfile.ZipFile(
        out_buf, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        names = zin.namelist()
        ordered_names = sorted(
            names,
            key=lambda n: (0 if n == "[Content_Types].xml" else 1, n),
        )
        for name in ordered_names:
            data = zin.read(name)
            info = zipfile.ZipInfo(filename=name, date_time=_FIXED_ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zout.writestr(info, data)

    return out_buf.getvalue()
