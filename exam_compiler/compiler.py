"""Deterministic Microsoft Word (.docx) compiler for Indian exam papers."""

from __future__ import annotations

from itertools import zip_longest

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Mm, Pt
from docx.table import Table, _Cell

from exam_compiler.ooxml import (
    add_formatted_runs,
    add_page_number_footer,
    apply_run_font,
    collapse_paragraph,
    enable_update_fields_on_open,
    ensure_cell_trailing_paragraph,
    serialize_deterministic_docx,
    set_cell_margins,
    set_cell_shading,
    set_cell_vertical_alignment,
    set_paragraph_borders,
    set_paragraph_shading,
    set_row_cant_split,
    set_section_columns,
    set_table_borders,
    set_table_cell_margins,
    set_table_custom_borders,
    set_table_fixed_layout,
)
from exam_compiler.presets import (
    A4_HEIGHT_MM,
    A4_WIDTH_MM,
    BOX_BORDER_COLOR,
    FONT_PRESETS,
    HEADER_SHADE_COLOR,
    LAYOUT_SPECS,
    LINE_SPACING_LATIN,
    MATCH_BORDER_COLOR,
    RULE_COLOR,
    SUBHEADER_SHADE_COLOR,
    TWO_COL_GAP_TWIPS,
    FontPreset,
    compute_question_col_widths,
    get_printable_width_twips,
)
from exam_compiler.schemas import (
    ExamData,
    ExamHeader,
    MatchFollowingQuestion,
    MCQQuestion,
    OrGroupQuestion,
    Question,
    Section,
    StandardQuestion,
    TemplateConfig,
)

_OPTION_LABELS = ("(a)", "(b)", "(c)", "(d)")
_Q_CELL_PAD_TB: int = 30
_Q_CELL_PAD_LR: int = 30
_NESTED_CLEARANCE: int = 40


def _format_marks(value: int | float) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _configure_normal_style(
    doc: DocxDocument,
    font_preset: FontPreset,
    size_pt: int,
) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = font_preset.latin
    normal.font.size = Pt(size_pt)
    pf = normal.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = LINE_SPACING_LATIN


def _configure_a4_margins(section, margin_inches: float) -> None:
    section.page_width = Mm(A4_WIDTH_MM)
    section.page_height = Mm(A4_HEIGHT_MM)
    m = Inches(margin_inches)
    section.top_margin = m
    section.bottom_margin = m
    section.left_margin = m
    section.right_margin = m
    section.header_distance = Inches(0.25)
    section.footer_distance = Inches(0.3)


def _add_spacer_paragraph(doc: DocxDocument, space_after_pt: float = 2.0) -> None:
    """Add a tiny collapsed spacer paragraph so Word does not merge adjacent tables."""
    p = doc.add_paragraph()
    collapse_paragraph(p, height_pt=2.0, space_after_pt=space_after_pt)


def _reset_cell_paragraph(cell: _Cell, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    p = cell.paragraphs[0]
    p.alignment = alignment
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    return p


def _add_instructions_block(
    doc: DocxDocument,
    instructions: list[str],
    font_preset: FontPreset,
    size_pt: int,
    compact: bool = False,
) -> None:
    if not instructions:
        return
    instr_size = max(9, size_pt - 1)
    heading = doc.add_paragraph()
    heading.paragraph_format.space_before = Pt(3 if compact else 5)
    heading.paragraph_format.space_after = Pt(1 if compact else 2)
    heading.paragraph_format.keep_with_next = True
    add_formatted_runs(heading, "General Instructions:", font_preset, instr_size, bold=True)

    for idx, item in enumerate(instructions, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1 if compact else 2)
        add_formatted_runs(p, f"{idx}. {item}", font_preset, instr_size)


def _render_classic_board_header(
    doc: DocxDocument,
    header: ExamHeader,
    font_preset: FontPreset,
    size_pt: int,
    printable_w: int,
) -> None:
    p_school = doc.add_paragraph()
    p_school.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_school.paragraph_format.space_before = Pt(0)
    p_school.paragraph_format.space_after = Pt(2)
    add_formatted_runs(p_school, header.school_name, font_preset, size_pt + 3, bold=True)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    add_formatted_runs(p_title, header.exam_title, font_preset, size_pt + 1, bold=True)

    half_w = printable_w // 2
    meta_table = doc.add_table(rows=2, cols=2)
    set_table_fixed_layout(meta_table, [half_w, printable_w - half_w])
    set_table_borders(meta_table, val="none")
    set_table_cell_margins(meta_table, top=20, bottom=20, left=20, right=20)

    meta_rows = [
        ((f"Class: {header.class_name}", WD_ALIGN_PARAGRAPH.LEFT), (f"Time: {header.duration}", WD_ALIGN_PARAGRAPH.RIGHT)),
        ((f"Subject: {header.subject}", WD_ALIGN_PARAGRAPH.LEFT), (f"Max. Marks: {header.max_marks}", WD_ALIGN_PARAGRAPH.RIGHT)),
    ]
    for r_idx, row_spec in enumerate(meta_rows):
        row = meta_table.rows[r_idx]
        set_row_cant_split(row)
        for c_idx, (text, align) in enumerate(row_spec):
            cell = row.cells[c_idx]
            set_cell_margins(cell, top=20, bottom=20, left=20, right=20)
            p = _reset_cell_paragraph(cell, align)
            add_formatted_runs(p, text, font_preset, size_pt, bold=True)

    rule_p = doc.add_paragraph()
    collapse_paragraph(rule_p, height_pt=2.0, space_after_pt=4.0)
    set_paragraph_borders(
        rule_p,
        bottom={"val": "double", "sz": "6", "space": "1", "color": RULE_COLOR},
    )

    _add_instructions_block(doc, header.instructions, font_preset, size_pt, compact=False)


def _render_modern_clean_header(
    doc: DocxDocument,
    header: ExamHeader,
    font_preset: FontPreset,
    size_pt: int,
    printable_w: int,
) -> None:
    half_w = printable_w // 2
    box = doc.add_table(rows=3, cols=2)
    outer = {"val": "single", "sz": "8", "space": "0", "color": BOX_BORDER_COLOR}
    inner = {"val": "single", "sz": "4", "space": "0", "color": MATCH_BORDER_COLOR}
    set_table_custom_borders(
        box,
        {
            "top": outer,
            "left": outer,
            "bottom": outer,
            "right": outer,
            "insideH": inner,
            "insideV": inner,
        },
    )

    # Row 0: merged title banner
    title_cell = box.rows[0].cells[0].merge(box.rows[0].cells[1])
    set_row_cant_split(box.rows[0])
    set_cell_shading(title_cell, HEADER_SHADE_COLOR)
    set_cell_margins(title_cell, top=80, bottom=80, left=100, right=100)

    p_school = _reset_cell_paragraph(title_cell, WD_ALIGN_PARAGRAPH.CENTER)
    p_school.paragraph_format.space_after = Pt(2)
    add_formatted_runs(p_school, header.school_name, font_preset, size_pt + 3, bold=True)

    p_title = title_cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(0)
    add_formatted_runs(p_title, header.exam_title, font_preset, size_pt + 1, bold=True)

    grid_data = [
        (("Class: ", header.class_name), ("Time: ", header.duration)),
        (("Subject: ", header.subject), ("Max. Marks: ", str(header.max_marks))),
    ]
    for idx, pair in enumerate(grid_data, start=1):
        row = box.rows[idx]
        set_row_cant_split(row)
        for c_idx, (label, val) in enumerate(pair):
            cell = row.cells[c_idx]
            set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
            p = _reset_cell_paragraph(cell, WD_ALIGN_PARAGRAPH.LEFT)
            add_formatted_runs(p, label, font_preset, size_pt, bold=True)
            add_formatted_runs(p, val, font_preset, size_pt, bold=False)

    set_table_fixed_layout(box, [half_w, printable_w - half_w])
    set_table_cell_margins(box, top=55, bottom=55, left=100, right=100)
    _add_instructions_block(doc, header.instructions, font_preset, size_pt, compact=False)


def _render_compact_two_col_header(
    doc: DocxDocument,
    header: ExamHeader,
    font_preset: FontPreset,
    size_pt: int,
    printable_w: int,
) -> None:
    p_school = doc.add_paragraph()
    p_school.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_school.paragraph_format.space_before = Pt(0)
    p_school.paragraph_format.space_after = Pt(1)
    add_formatted_runs(p_school, header.school_name, font_preset, size_pt + 2, bold=True)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(3)
    add_formatted_runs(p_title, header.exam_title, font_preset, size_pt, bold=True)

    q_w = printable_w // 4
    widths = [q_w, q_w, q_w, printable_w - 3 * q_w]
    bar = doc.add_table(rows=1, cols=4)
    set_table_fixed_layout(bar, widths)
    set_table_borders(bar, val="none")
    set_table_cell_margins(bar, top=20, bottom=20, left=20, right=20)
    set_row_cant_split(bar.rows[0])

    items = [
        (f"Class: {header.class_name}", WD_ALIGN_PARAGRAPH.LEFT),
        (f"Sub: {header.subject}", WD_ALIGN_PARAGRAPH.LEFT),
        (f"Time: {header.duration}", WD_ALIGN_PARAGRAPH.CENTER),
        (f"Max. Marks: {header.max_marks}", WD_ALIGN_PARAGRAPH.RIGHT),
    ]
    for c_idx, (txt, align) in enumerate(items):
        cell = bar.rows[0].cells[c_idx]
        set_cell_margins(cell, top=20, bottom=20, left=20, right=20)
        p = _reset_cell_paragraph(cell, align)
        add_formatted_runs(p, txt, font_preset, max(9, size_pt - 1), bold=True)

    rule_p = doc.add_paragraph()
    collapse_paragraph(rule_p, height_pt=2.0, space_after_pt=2.0)
    set_paragraph_borders(
        rule_p,
        bottom={"val": "single", "sz": "6", "space": "1", "color": RULE_COLOR},
    )

    _add_instructions_block(doc, header.instructions, font_preset, size_pt, compact=True)


def _render_section_heading(
    doc: DocxDocument,
    section: Section,
    template_config: TemplateConfig,
    font_preset: FontPreset,
) -> None:
    size_pt = template_config.font_size_pt
    layout = template_config.layout

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6 if layout == "compact_two_col" else 8)
    p.paragraph_format.space_after = Pt(3 if layout == "compact_two_col" else 4)
    p.paragraph_format.keep_with_next = True

    heading_text = f"{section.label}. {section.title} ({section.marks_note})"
    add_formatted_runs(p, heading_text, font_preset, size_pt, bold=True)

    if layout == "classic_board":
        border = {"val": "single", "sz": "4", "space": "3", "color": RULE_COLOR}
        set_paragraph_borders(p, top=border, bottom=border)
    elif layout == "modern_clean":
        set_paragraph_shading(p, HEADER_SHADE_COLOR)
        set_paragraph_borders(
            p,
            bottom={"val": "single", "sz": "6", "space": "3", "color": BOX_BORDER_COLOR},
        )
    else:
        set_paragraph_borders(
            p,
            bottom={"val": "single", "sz": "4", "space": "2", "color": BOX_BORDER_COLOR},
        )


def _init_question_table(
    doc: DocxDocument,
    rows: int,
    col_widths: list[int],
) -> Table:
    table = doc.add_table(rows=rows, cols=len(col_widths))
    set_table_fixed_layout(table, col_widths)
    set_table_borders(table, val="none")
    set_table_cell_margins(
        table,
        top=_Q_CELL_PAD_TB,
        bottom=_Q_CELL_PAD_TB,
        left=_Q_CELL_PAD_LR,
        right=_Q_CELL_PAD_LR,
    )
    for row in table.rows:
        set_row_cant_split(row)
        for cell in row.cells:
            set_cell_vertical_alignment(cell, "top")
            set_cell_margins(
                cell,
                top=_Q_CELL_PAD_TB,
                bottom=_Q_CELL_PAD_TB,
                left=_Q_CELL_PAD_LR,
                right=_Q_CELL_PAD_LR,
            )
    return table


def _populate_qno_and_marks(
    row_cells: list[_Cell],
    q_num: str,
    marks_val: int | float | None,
    marks_style: str,
    font_preset: FontPreset,
    size_pt: int,
    keep_with_next: bool = False,
) -> None:
    p_num = _reset_cell_paragraph(row_cells[0], WD_ALIGN_PARAGRAPH.LEFT)
    p_num.paragraph_format.keep_with_next = keep_with_next
    if q_num:
        add_formatted_runs(p_num, f"{q_num}.", font_preset, size_pt, bold=True)

    if marks_style == "right_column" and len(row_cells) >= 3:
        p_marks = _reset_cell_paragraph(row_cells[2], WD_ALIGN_PARAGRAPH.RIGHT)
        p_marks.paragraph_format.keep_with_next = keep_with_next
        if marks_val is not None:
            add_formatted_runs(
                p_marks,
                f"[{_format_marks(marks_val)}]",
                font_preset,
                size_pt,
                bold=True,
            )


def _render_standard_question(
    doc: DocxDocument,
    q: StandardQuestion,
    col_widths: list[int],
    template_config: TemplateConfig,
    font_preset: FontPreset,
) -> None:
    size_pt = template_config.font_size_pt
    marks_style = template_config.marks_style
    table = _init_question_table(doc, rows=1, col_widths=col_widths)
    row = table.rows[0]

    _populate_qno_and_marks(
        row.cells,
        q.num,
        q.marks,
        marks_style,
        font_preset,
        size_pt,
    )

    body_cell = row.cells[1]
    p_body = _reset_cell_paragraph(body_cell, WD_ALIGN_PARAGRAPH.LEFT)
    add_formatted_runs(p_body, q.text, font_preset, size_pt)
    if marks_style == "inline":
        add_formatted_runs(
            p_body,
            f" [{_format_marks(q.marks)}]",
            font_preset,
            size_pt,
            bold=True,
        )

    if q.sub_parts:
        p_body.paragraph_format.keep_with_next = True
        for idx, sp in enumerate(q.sub_parts):
            p_sp = body_cell.add_paragraph()
            p_sp.paragraph_format.left_indent = Inches(0.2)
            p_sp.paragraph_format.space_before = Pt(2)
            p_sp.paragraph_format.space_after = Pt(0)
            if idx < len(q.sub_parts) - 1:
                p_sp.paragraph_format.keep_with_next = True
            add_formatted_runs(
                p_sp,
                f"({sp.label}) {sp.text} ",
                font_preset,
                size_pt,
            )
            add_formatted_runs(
                p_sp,
                f"[{_format_marks(sp.marks)}]",
                font_preset,
                size_pt,
                bold=True,
            )


def _render_mcq_question(
    doc: DocxDocument,
    q: MCQQuestion,
    col_widths: list[int],
    template_config: TemplateConfig,
    font_preset: FontPreset,
) -> None:
    size_pt = template_config.font_size_pt
    marks_style = template_config.marks_style
    table = _init_question_table(doc, rows=1, col_widths=col_widths)
    row = table.rows[0]

    _populate_qno_and_marks(
        row.cells,
        q.num,
        q.marks,
        marks_style,
        font_preset,
        size_pt,
    )

    body_cell = row.cells[1]
    p_stem = _reset_cell_paragraph(body_cell, WD_ALIGN_PARAGRAPH.LEFT)
    p_stem.paragraph_format.keep_with_next = True
    p_stem.paragraph_format.space_after = Pt(2)
    add_formatted_runs(p_stem, q.text, font_preset, size_pt)
    if marks_style == "inline":
        add_formatted_runs(
            p_stem,
            f" [{_format_marks(q.marks)}]",
            font_preset,
            size_pt,
            bold=True,
        )

    if template_config.mcq_grid == "2x2":
        inner_w = max(col_widths[1] - (2 * _Q_CELL_PAD_LR) - _NESTED_CLEARANCE, 1000)
        half_w = inner_w // 2
        sub_table = body_cell.add_table(rows=2, cols=2)
        set_table_fixed_layout(sub_table, [half_w, inner_w - half_w])
        set_table_borders(sub_table, val="none")
        set_table_cell_margins(sub_table, top=20, bottom=20, left=20, right=40)

        for r_idx in range(2):
            sub_row = sub_table.rows[r_idx]
            set_row_cant_split(sub_row)
            for c_idx in range(2):
                opt_idx = r_idx * 2 + c_idx
                opt_cell = sub_row.cells[c_idx]
                set_cell_vertical_alignment(opt_cell, "top")
                set_cell_margins(opt_cell, top=20, bottom=20, left=20, right=40)
                p_opt = _reset_cell_paragraph(opt_cell, WD_ALIGN_PARAGRAPH.LEFT)
                add_formatted_runs(
                    p_opt,
                    f"{_OPTION_LABELS[opt_idx]} {q.options[opt_idx]}",
                    font_preset,
                    size_pt,
                )

        ensure_cell_trailing_paragraph(body_cell)
    else:
        for opt_idx, opt_text in enumerate(q.options):
            p_opt = body_cell.add_paragraph()
            p_opt.paragraph_format.left_indent = Inches(0.18)
            p_opt.paragraph_format.space_before = Pt(1)
            p_opt.paragraph_format.space_after = Pt(1)
            if opt_idx < len(q.options) - 1:
                p_opt.paragraph_format.keep_with_next = True
            add_formatted_runs(
                p_opt,
                f"{_OPTION_LABELS[opt_idx]} {opt_text}",
                font_preset,
                size_pt,
            )


def _render_or_group_question(
    doc: DocxDocument,
    q: OrGroupQuestion,
    col_widths: list[int],
    template_config: TemplateConfig,
    font_preset: FontPreset,
) -> None:
    size_pt = template_config.font_size_pt
    marks_style = template_config.marks_style
    table = _init_question_table(doc, rows=3, col_widths=col_widths)

    choice_a, choice_b = q.choices

    # Row 0: Choice A (keep_with_next=True so Choice A stays bound to OR)
    row_a = table.rows[0]
    _populate_qno_and_marks(
        row_a.cells,
        q.num,
        choice_a.marks,
        marks_style,
        font_preset,
        size_pt,
        keep_with_next=True,
    )
    p_a = _reset_cell_paragraph(row_a.cells[1], WD_ALIGN_PARAGRAPH.LEFT)
    p_a.paragraph_format.keep_with_next = True
    add_formatted_runs(p_a, choice_a.text, font_preset, size_pt)
    if marks_style == "inline":
        add_formatted_runs(
            p_a,
            f" [{_format_marks(choice_a.marks)}]",
            font_preset,
            size_pt,
            bold=True,
        )

    # Row 1: Centered bold OR divider (keep_with_next=True so OR stays bound to Choice B)
    row_or = table.rows[1]
    _populate_qno_and_marks(
        row_or.cells,
        "",
        None,
        marks_style,
        font_preset,
        size_pt,
        keep_with_next=True,
    )
    for cell in row_or.cells:
        set_cell_margins(cell, top=15, bottom=15, left=30, right=30)
    p_or = _reset_cell_paragraph(row_or.cells[1], WD_ALIGN_PARAGRAPH.CENTER)
    p_or.paragraph_format.keep_with_next = True
    add_formatted_runs(p_or, "OR", font_preset, size_pt, bold=True)

    # Row 2: Choice B
    row_b = table.rows[2]
    _populate_qno_and_marks(
        row_b.cells,
        "",
        choice_b.marks,
        marks_style,
        font_preset,
        size_pt,
        keep_with_next=False,
    )
    p_b = _reset_cell_paragraph(row_b.cells[1], WD_ALIGN_PARAGRAPH.LEFT)
    add_formatted_runs(p_b, choice_b.text, font_preset, size_pt)
    if marks_style == "inline":
        add_formatted_runs(
            p_b,
            f" [{_format_marks(choice_b.marks)}]",
            font_preset,
            size_pt,
            bold=True,
        )


def _render_match_following_question(
    doc: DocxDocument,
    q: MatchFollowingQuestion,
    col_widths: list[int],
    template_config: TemplateConfig,
    font_preset: FontPreset,
) -> None:
    size_pt = template_config.font_size_pt
    marks_style = template_config.marks_style
    table = _init_question_table(doc, rows=1, col_widths=col_widths)
    row = table.rows[0]

    _populate_qno_and_marks(
        row.cells,
        q.num,
        q.marks,
        marks_style,
        font_preset,
        size_pt,
    )

    body_cell = row.cells[1]
    p_prompt = _reset_cell_paragraph(body_cell, WD_ALIGN_PARAGRAPH.LEFT)
    p_prompt.paragraph_format.keep_with_next = True
    p_prompt.paragraph_format.space_after = Pt(3)
    add_formatted_runs(p_prompt, q.prompt, font_preset, size_pt)
    if marks_style == "inline":
        add_formatted_runs(
            p_prompt,
            f" [{_format_marks(q.marks)}]",
            font_preset,
            size_pt,
            bold=True,
        )

    pairs = list(zip_longest(q.left_column, q.right_column, fillvalue=""))
    inner_w = max(col_widths[1] - (2 * _Q_CELL_PAD_LR) - _NESTED_CLEARANCE, 1000)
    half_w = inner_w // 2

    match_table = body_cell.add_table(rows=len(pairs) + 1, cols=2)
    set_table_fixed_layout(match_table, [half_w, inner_w - half_w])
    set_table_borders(match_table, val="single", sz="4", color=MATCH_BORDER_COLOR)
    set_table_cell_margins(match_table, top=45, bottom=45, left=80, right=80)

    # Shaded header row
    hdr_row = match_table.rows[0]
    set_row_cant_split(hdr_row)
    for c_idx, heading in enumerate(("Column A", "Column B")):
        cell = hdr_row.cells[c_idx]
        set_cell_shading(cell, SUBHEADER_SHADE_COLOR)
        set_cell_vertical_alignment(cell, "center")
        set_cell_margins(cell, top=50, bottom=50, left=80, right=80)
        p_h = _reset_cell_paragraph(cell, WD_ALIGN_PARAGRAPH.LEFT)
        add_formatted_runs(p_h, heading, font_preset, size_pt, bold=True)

    # Pair rows
    for idx, (left_item, right_item) in enumerate(pairs, start=1):
        m_row = match_table.rows[idx]
        set_row_cant_split(m_row)
        for c_idx, txt in enumerate((left_item, right_item)):
            cell = m_row.cells[c_idx]
            set_cell_vertical_alignment(cell, "top")
            set_cell_margins(cell, top=45, bottom=45, left=80, right=80)
            p_m = _reset_cell_paragraph(cell, WD_ALIGN_PARAGRAPH.LEFT)
            add_formatted_runs(p_m, txt, font_preset, size_pt)

    ensure_cell_trailing_paragraph(body_cell)


def _render_question(
    doc: DocxDocument,
    q: Question,
    col_widths: list[int],
    template_config: TemplateConfig,
    font_preset: FontPreset,
) -> None:
    if isinstance(q, StandardQuestion):
        _render_standard_question(doc, q, col_widths, template_config, font_preset)
    elif isinstance(q, MCQQuestion):
        _render_mcq_question(doc, q, col_widths, template_config, font_preset)
    elif isinstance(q, OrGroupQuestion):
        _render_or_group_question(doc, q, col_widths, template_config, font_preset)
    elif isinstance(q, MatchFollowingQuestion):
        _render_match_following_question(doc, q, col_widths, template_config, font_preset)
    else:
        raise TypeError(f"Unsupported question type: {type(q)!r}")


def compile_exam_docx(exam_data: ExamData, template_config: TemplateConfig) -> bytes:
    """Compile validated ExamData and TemplateConfig into deterministic .docx bytes."""
    doc = Document()
    font_preset = FONT_PRESETS[template_config.font_preset]
    layout_spec = LAYOUT_SPECS[template_config.layout]
    size_pt = template_config.font_size_pt

    _configure_normal_style(doc, font_preset, size_pt)
    enable_update_fields_on_open(doc)

    sec0 = doc.sections[0]
    _configure_a4_margins(sec0, layout_spec.margin_inches)
    add_page_number_footer(sec0, font_preset, size_pt=max(9, size_pt - 2))

    printable_w = get_printable_width_twips(template_config.layout)

    if template_config.layout == "classic_board":
        _render_classic_board_header(doc, exam_data.header, font_preset, size_pt, printable_w)
    elif template_config.layout == "modern_clean":
        _render_modern_clean_header(doc, exam_data.header, font_preset, size_pt, printable_w)
    elif template_config.layout == "compact_two_col":
        _render_compact_two_col_header(doc, exam_data.header, font_preset, size_pt, printable_w)
        body_section = doc.add_section(WD_SECTION.CONTINUOUS)
        collapse_paragraph(doc.paragraphs[-1], height_pt=1.0, space_after_pt=0.0)
        _configure_a4_margins(body_section, layout_spec.margin_inches)
        body_section.footer.is_linked_to_previous = True
        set_section_columns(
            body_section,
            num_cols=2,
            space_twips=TWO_COL_GAP_TWIPS,
            sep=True,
        )
    else:
        raise ValueError(f"Unsupported layout: {template_config.layout!r}")

    col_widths = compute_question_col_widths(
        template_config.layout,
        template_config.marks_style,
    )

    for section in exam_data.sections:
        _render_section_heading(doc, section, template_config, font_preset)
        for q_idx, question in enumerate(section.questions):
            _render_question(doc, question, col_widths, template_config, font_preset)
            if q_idx < len(section.questions) - 1:
                _add_spacer_paragraph(doc, space_after_pt=2.0)

    return serialize_deterministic_docx(doc)
