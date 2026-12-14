"""Pytest verification suite for exam_compiler OOXML formatting, pagination, and marks auditing."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

import pytest
from docx import Document
from docx.oxml.ns import qn

from exam_compiler.audit import audit_marks
from exam_compiler.compiler import compile_exam_docx
from exam_compiler.ooxml import add_formatted_runs, has_devanagari, has_kannada
from exam_compiler.presets import (
    FONT_PRESETS,
    LAYOUT_SPECS,
    LINE_SPACING_INDIC,
    LINE_SPACING_LATIN,
    MARKS_COL_TWIPS,
    QNO_COL_TWIPS,
    get_body_column_width_twips,
)
from exam_compiler.schemas import ExamData, TemplateConfig

FIXTURE_PATH = Path(__file__).resolve().parent.parent / "fixtures" / "sample_bilingual_exam.json"


@pytest.fixture(scope="module")
def sample_exam() -> ExamData:
    raw = json.loads(FIXTURE_PATH.read_text(encoding="utf-8"))
    return ExamData.model_validate(raw)


def _open_docx(docx_bytes: bytes) -> Document:
    return Document(io.BytesIO(docx_bytes))


def _iter_all_tables(doc: Document):
    """Yield every w:tbl in the document body, including nested sub-tables."""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        yield tbl


def _get_question_tables(doc: Document, marks_style: str = "right_column") -> list:
    """Return top-level question tables (3 cols for right_column, 2 cols for inline excluding header tables)."""
    expected_cols = 3 if marks_style == "right_column" else 2
    q_tables = []
    for tbl in doc.tables:
        grid = tbl._tbl.find(qn("w:tblGrid"))
        if grid is None:
            continue
        cols = grid.findall(qn("w:gridCol"))
        if len(cols) != expected_cols:
            continue
        first_col_w = int(cols[0].get(qn("w:w")))
        if first_col_w == QNO_COL_TWIPS:
            q_tables.append(tbl)
    return q_tables


@pytest.mark.parametrize("layout", ["classic_board", "modern_clean", "compact_two_col"])
@pytest.mark.parametrize("font_preset", ["classic_board", "modern_clean", "clear_print", "compact"])
def test_all_layouts_and_presets_compile(sample_exam: ExamData, layout: str, font_preset: str) -> None:
    cfg = TemplateConfig(layout=layout, font_preset=font_preset)
    data = compile_exam_docx(sample_exam, cfg)
    assert isinstance(data, bytes)
    assert len(data) > 5000
    doc = _open_docx(data)
    assert len(doc.tables) >= 10


def test_deterministic_output(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="modern_clean", font_preset="modern_clean", font_size_pt=11)
    first = compile_exam_docx(sample_exam, cfg)
    second = compile_exam_docx(sample_exam, cfg)
    assert first == second


@pytest.mark.parametrize("layout", ["classic_board", "modern_clean", "compact_two_col"])
def test_all_question_rows_have_cant_split(sample_exam: ExamData, layout: str) -> None:
    cfg = TemplateConfig(layout=layout, font_preset="classic_board")
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))

    q_tables = _get_question_tables(doc, marks_style=cfg.marks_style)
    assert len(q_tables) == 10

    for tbl in q_tables:
        for tr in tbl._tbl.iter(qn("w:tr")):
            trPr = tr.find(qn("w:trPr"))
            assert trPr is not None, "Table row missing w:trPr"
            assert trPr.find(qn("w:cantSplit")) is not None, "Table row missing <w:cantSplit/>"


@pytest.mark.parametrize("font_preset", ["classic_board", "modern_clean", "clear_print", "compact"])
@pytest.mark.parametrize("font_size_pt", [10, 11, 12])
def test_complex_script_fonts_and_sizes(
    sample_exam: ExamData,
    font_preset: str,
    font_size_pt: int,
) -> None:
    cfg = TemplateConfig(layout="classic_board", font_preset=font_preset, font_size_pt=font_size_pt)
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))
    preset = FONT_PRESETS[font_preset]
    expected_sz = str(font_size_pt * 2)

    kn_runs_checked = 0
    hi_runs_checked = 0
    bold_indic_checked = 0

    for r in doc.element.body.iter(qn("w:r")):
        text = "".join(t.text or "" for t in r.findall(qn("w:t")))
        if not text:
            continue
        is_kn = has_kannada(text)
        is_hi = has_devanagari(text)
        if not (is_kn or is_hi):
            continue

        assert not (is_kn and is_hi), f"Kannada and Hindi mixed in single run: {text!r}"

        rPr = r.find(qn("w:rPr"))
        assert rPr is not None
        rFonts = rPr.find(qn("w:rFonts"))
        assert rFonts is not None

        assert rFonts.get(qn("w:ascii")) == preset.latin
        assert rFonts.get(qn("w:hAnsi")) == preset.latin
        assert rFonts.get(qn("w:cstheme")) is None
        assert rFonts.get(qn("w:asciiTheme")) is None

        if is_kn:
            assert rFonts.get(qn("w:cs")) == preset.kannada
            assert rFonts.get(qn("w:hint")) == "cs"
            lang = rPr.find(qn("w:lang"))
            assert lang is not None and lang.get(qn("w:bidi")) == "kn-IN"
            kn_runs_checked += 1
        if is_hi:
            assert rFonts.get(qn("w:cs")) == preset.hindi
            assert rFonts.get(qn("w:hint")) == "cs"
            lang = rPr.find(qn("w:lang"))
            assert lang is not None and lang.get(qn("w:bidi")) == "hi-IN"
            hi_runs_checked += 1

        sz = rPr.find(qn("w:sz"))
        szCs = rPr.find(qn("w:szCs"))
        assert sz is not None and szCs is not None
        assert sz.get(qn("w:val")) is not None
        assert szCs.get(qn("w:val")) == sz.get(qn("w:val"))

        # Question body runs match configured font_size_pt
        if rPr.find(qn("w:b")) is not None:
            assert rPr.find(qn("w:bCs")) is not None
            bold_indic_checked += 1

    assert kn_runs_checked >= 5
    assert hi_runs_checked >= 5
    assert bold_indic_checked >= 1

    # Verify body question stems specifically use expected_sz = 2 * font_size_pt
    q_tables = _get_question_tables(doc)
    for q_tbl in q_tables:
        for r in q_tbl._tbl.iter(qn("w:r")):
            txt = "".join(t.text or "" for t in r.findall(qn("w:t")))
            if has_kannada(txt) or has_devanagari(txt):
                rPr = r.find(qn("w:rPr"))
                assert rPr.find(qn("w:szCs")).get(qn("w:val")) == expected_sz


def test_mixed_kannada_hindi_paragraph_splits_and_line_spacing() -> None:
    doc = Document()
    preset = FONT_PRESETS["classic_board"]

    p_mixed = doc.add_paragraph()
    add_formatted_runs(p_mixed, "Compare ಕನ್ನಡ and हिन्दी scripts", preset, 11, bold=True)
    assert p_mixed.paragraph_format.line_spacing == pytest.approx(LINE_SPACING_INDIC)

    kn_fonts = []
    hi_fonts = []
    for run in p_mixed.runs:
        rPr = run._r.find(qn("w:rPr"))
        assert rPr.find(qn("w:b")) is not None
        assert rPr.find(qn("w:bCs")) is not None
        cs_font = rPr.find(qn("w:rFonts")).get(qn("w:cs"))
        if has_kannada(run.text):
            kn_fonts.append(cs_font)
        if has_devanagari(run.text):
            hi_fonts.append(cs_font)

    assert kn_fonts == ["Tunga"]
    assert hi_fonts == ["Mangal"]

    p_latin = doc.add_paragraph()
    add_formatted_runs(p_latin, "Pure English physics question.", preset, 11)
    assert p_latin.paragraph_format.line_spacing == pytest.approx(LINE_SPACING_LATIN)


@pytest.mark.parametrize("marks_style", ["right_column", "inline"])
def test_fixed_layout_and_column_widths(sample_exam: ExamData, marks_style: str) -> None:
    cfg = TemplateConfig(layout="classic_board", marks_style=marks_style)
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))

    q_tables = _get_question_tables(doc, marks_style=marks_style)
    assert len(q_tables) == 10

    expected_total = get_body_column_width_twips("classic_board")

    for tbl in q_tables:
        tblPr = tbl._tbl.tblPr
        tblLayout = tblPr.find(qn("w:tblLayout"))
        assert tblLayout is not None
        assert tblLayout.get(qn("w:type")) == "fixed"

        tblBorders = tblPr.find(qn("w:tblBorders"))
        assert tblBorders is not None
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            assert tblBorders.find(qn(f"w:{side}")).get(qn("w:val")) == "none"

        cols = [int(c.get(qn("w:w"))) for c in tbl._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))]
        assert sum(cols) == expected_total
        assert cols[0] == QNO_COL_TWIPS
        if marks_style == "right_column":
            assert len(cols) == 3
            assert cols[2] == MARKS_COL_TWIPS
        else:
            assert len(cols) == 2

        for row in tbl.rows:
            for idx, cell in enumerate(row.cells):
                tcW = cell._tc.get_or_add_tcPr().find(qn("w:tcW"))
                assert tcW is not None
                assert tcW.get(qn("w:type")) == "dxa"
                assert int(tcW.get(qn("w:w"))) == cols[idx]


def test_compact_two_col_section_xml_and_widths(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="compact_two_col", font_preset="compact")
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))

    assert len(doc.sections) == 2
    body_sectPr = doc.sections[1]._sectPr
    cols = body_sectPr.find(qn("w:cols"))
    assert cols is not None
    assert cols.get(qn("w:num")) == "2"
    assert cols.get(qn("w:space")) == "360"

    expected_col_w = get_body_column_width_twips("compact_two_col")
    assert expected_col_w == 5053

    q_tables = _get_question_tables(doc, marks_style="right_column")
    assert len(q_tables) == 10
    for tbl in q_tables:
        tblW = tbl._tbl.tblPr.find(qn("w:tblW"))
        assert int(tblW.get(qn("w:w"))) == expected_col_w


@pytest.mark.parametrize("layout", ["classic_board", "modern_clean", "compact_two_col"])
def test_page_size_margins_and_footer(sample_exam: ExamData, layout: str) -> None:
    cfg = TemplateConfig(layout=layout)
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))

    expected_margin = LAYOUT_SPECS[layout].margin_inches
    for sec in doc.sections:
        assert sec.page_width.mm == pytest.approx(210.0, abs=0.5)
        assert sec.page_height.mm == pytest.approx(297.0, abs=0.5)
        assert sec.left_margin.inches == pytest.approx(expected_margin, abs=0.01)
        assert sec.right_margin.inches == pytest.approx(expected_margin, abs=0.01)
        assert sec.top_margin.inches == pytest.approx(expected_margin, abs=0.01)
        assert sec.bottom_margin.inches == pytest.approx(expected_margin, abs=0.01)

    footer_xml = doc.sections[0].footer._element.xml
    assert "PAGE" in footer_xml
    assert "NUMPAGES" in footer_xml


def test_pagination_keep_with_next(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="classic_board")
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))

    # Section headings should have keep_with_next = True
    section_headings = [
        p for p in doc.paragraphs
        if any(p.text.startswith(f"{lbl}. ") for lbl in ("I", "II", "III"))
    ]
    assert len(section_headings) == 3
    for p in section_headings:
        assert p.paragraph_format.keep_with_next is True

    q_tables = _get_question_tables(doc)
    # Q1..Q4 are MCQs -> stem paragraph keep_with_next is True
    for mcq_tbl in q_tables[:4]:
        stem_p = mcq_tbl.rows[0].cells[1].paragraphs[0]
        assert stem_p.paragraph_format.keep_with_next is True

    # Q9 and Q10 are or_groups -> Row 0 and Row 1 ("OR") paragraphs keep_with_next is True
    for or_tbl in q_tables[8:]:
        assert len(or_tbl.rows) == 3
        assert or_tbl.rows[0].cells[1].paragraphs[0].paragraph_format.keep_with_next is True
        or_p = or_tbl.rows[1].cells[1].paragraphs[0]
        assert or_p.text.strip() == "OR"
        assert or_p.paragraph_format.keep_with_next is True


def test_question_types_rendering_and_cell_validity(sample_exam: ExamData) -> None:
    # Test 2x2 MCQ grid & match_following borders
    doc_2x2 = _open_docx(
        compile_exam_docx(sample_exam, TemplateConfig(mcq_grid="2x2"))
    )
    q_tables_2x2 = _get_question_tables(doc_2x2)
    mcq1_nested = q_tables_2x2[0].rows[0].cells[1].tables
    assert len(mcq1_nested) == 1
    assert len(mcq1_nested[0].rows) == 2
    assert len(mcq1_nested[0].columns) == 2

    match_nested = q_tables_2x2[7].rows[0].cells[1].tables
    assert len(match_nested) == 1
    match_borders = match_nested[0]._tbl.tblPr.find(qn("w:tblBorders"))
    assert match_borders.find(qn("w:top")).get(qn("w:color")) == "CCCCCC"
    assert match_borders.find(qn("w:insideH")).get(qn("w:val")) == "single"

    # OOXML validity: every <w:tc> in the document must end with <w:p>
    for tc in doc_2x2.element.body.iter(qn("w:tc")):
        children = list(tc)
        assert children and children[-1].tag == qn("w:p"), "Table cell does not end with <w:p>"

    # Test vertical MCQ grid (no nested sub-table)
    doc_vert = _open_docx(
        compile_exam_docx(sample_exam, TemplateConfig(mcq_grid="vertical"))
    )
    q_tables_vert = _get_question_tables(doc_vert)
    mcq1_cell = q_tables_vert[0].rows[0].cells[1]
    assert len(mcq1_cell.tables) == 0
    assert len(mcq1_cell.paragraphs) == 5  # stem + 4 options


def test_audit_marks(sample_exam: ExamData) -> None:
    result = audit_marks(sample_exam)
    assert result.declared_max_marks == 25
    assert result.calculated_total_marks == 25.0
    assert result.is_match is True
    assert result.discrepancy == 0.0
    assert result.warnings == []
    assert [s.calculated_marks for s in result.section_breakdown] == [4.0, 11.0, 10.0]

    # Mismatch against header.max_marks
    mismatched = sample_exam.model_copy(deep=True)
    mismatched.header.max_marks = 30
    res_mismatch = audit_marks(mismatched)
    assert res_mismatch.is_match is False
    assert res_mismatch.discrepancy == -5.0
    assert any("does not match" in w for w in res_mismatch.warnings)

    # Unequal or_group choices should emit a warning and count Choice A
    unequal_or = sample_exam.model_copy(deep=True)
    unequal_or.sections[2].questions[0].choices[1].marks = 4
    res_or = audit_marks(unequal_or)
    assert res_or.calculated_total_marks == 25.0
    assert any("unequal branch marks" in w for w in res_or.warnings)

    # Sub-parts sum mismatch should emit a warning
    bad_sub = sample_exam.model_copy(deep=True)
    bad_sub.sections[1].questions[0].sub_parts[0].marks = 1.0
    res_sub = audit_marks(bad_sub)
    assert any("sub_parts sum" in w for w in res_sub.warnings)


def test_compact_two_col_continuous_break_and_collapsed_p(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="compact_two_col", font_preset="classic_board")
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))

    assert len(doc.sections) == 2
    body_sectPr = doc.sections[1]._sectPr
    sec_type = body_sectPr.find(qn("w:type"))
    assert sec_type is not None
    assert sec_type.get(qn("w:val")) == "continuous"

    # Find the section-break paragraph carrying the first w:sectPr and verify it is collapsed
    sec_break_ps = [
        p for p in doc.paragraphs
        if p._p.find(qn("w:pPr")) is not None and p._p.find(qn("w:pPr")).find(qn("w:sectPr")) is not None
    ]
    assert len(sec_break_ps) == 1
    pPr = sec_break_ps[0]._p.find(qn("w:pPr"))
    spacing = pPr.find(qn("w:spacing"))
    assert spacing is not None
    assert spacing.get(qn("w:before")) == "0"
    assert spacing.get(qn("w:after")) == "0"
    assert spacing.get(qn("w:line")) == "20"
    assert spacing.get(qn("w:lineRule")) == "exact"


def test_nested_trailing_paragraphs_collapsed(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="classic_board", mcq_grid="2x2")
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))
    q_tables = _get_question_tables(doc)

    # Q1..Q4 (MCQs) and Q8 (match_following) have nested tables inside Col 2
    nested_outer_cells = [q_tables[i].rows[0].cells[1] for i in (0, 1, 2, 3, 7)]
    for cell in nested_outer_cells:
        assert len(cell.tables) == 1
        children = list(cell._tc)
        assert children[-1].tag == qn("w:p")
        pPr = children[-1].find(qn("w:pPr"))
        assert pPr is not None
        spacing = pPr.find(qn("w:spacing"))
        assert spacing is not None
        assert spacing.get(qn("w:before")) == "0"
        assert spacing.get(qn("w:after")) == "0"
        assert spacing.get(qn("w:line")) == "20"
        assert spacing.get(qn("w:lineRule")) == "exact"
        p_rPr = pPr.find(qn("w:rPr"))
        assert p_rPr is not None
        assert p_rPr.find(qn("w:sz")).get(qn("w:val")) == "2"
        assert p_rPr.find(qn("w:szCs")).get(qn("w:val")) == "2"


def test_nested_table_width_clearance_and_tblpr_order(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="compact_two_col", mcq_grid="2x2")
    doc = _open_docx(compile_exam_docx(sample_exam, cfg))
    q_tables = _get_question_tables(doc)

    # Verify nested sub-table width + outer Col 2 padding < outer Col 2 width
    for idx in (0, 1, 2, 3, 7):
        outer_cell = q_tables[idx].rows[0].cells[1]
        tcPr = outer_cell._tc.find(qn("w:tcPr"))
        outer_w = int(tcPr.find(qn("w:tcW")).get(qn("w:w")))
        tcMar = tcPr.find(qn("w:tcMar"))
        pad_lr = int(tcMar.find(qn("w:left")).get(qn("w:w"))) + int(tcMar.find(qn("w:right")).get(qn("w:w")))

        nested_tbl = outer_cell.tables[0]._tbl
        nested_w = int(nested_tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")))
        assert nested_w + pad_lr < outer_w

    # Verify strict w:tblPr child order on every table in the document
    expected_order = [
        qn("w:tblW"),
        qn("w:tblInd"),
        qn("w:tblBorders"),
        qn("w:tblLayout"),
        qn("w:tblCellMar"),
        qn("w:tblLook"),
    ]
    for tbl in _iter_all_tables(doc):
        tags = [child.tag for child in list(tbl.tblPr) if child.tag in expected_order]
        assert tags == sorted(tags, key=expected_order.index)
        assert qn("w:tblCellMar") in tags


def test_footer_update_fields_on_open_and_dirty_flags(sample_exam: ExamData) -> None:
    cfg = TemplateConfig(layout="classic_board")
    docx_bytes = compile_exam_docx(sample_exam, cfg)

    with zipfile.ZipFile(io.BytesIO(docx_bytes), "r") as zf:
        settings_xml = zf.read("word/settings.xml")
    settings_root = ET.fromstring(settings_xml)
    update_el = settings_root.find(qn("w:updateFields"))
    assert update_el is not None
    assert update_el.get(qn("w:val")) == "true"

    doc = _open_docx(docx_bytes)
    footer_el = doc.sections[0].footer._element
    begins = [
        el for el in footer_el.iter(qn("w:fldChar"))
        if el.get(qn("w:fldCharType")) == "begin"
    ]
    assert len(begins) == 2
    for b in begins:
        assert b.get(qn("w:dirty")) == "true"
