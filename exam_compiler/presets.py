"""Font presets, page geometry, margins, and layout constants."""

from __future__ import annotations

from dataclasses import dataclass

# Page size: A4 (210mm x 297mm)
A4_WIDTH_MM: float = 210.0
A4_HEIGHT_MM: float = 297.0

TWIPS_PER_INCH: int = 1440
A4_WIDTH_TWIPS: int = 11906
A4_HEIGHT_TWIPS: int = 16838

# Fixed question table column widths
QNO_COL_INCHES: float = 0.45  # 648 twips
MARKS_COL_INCHES: float = 0.55  # 792 twips
QNO_COL_TWIPS: int = round(QNO_COL_INCHES * TWIPS_PER_INCH)
MARKS_COL_TWIPS: int = round(MARKS_COL_INCHES * TWIPS_PER_INCH)

# Two-column gap
TWO_COL_GAP_TWIPS: int = 360

# Line spacing multipliers (taller for Kannada ottaksharas & Hindi matras)
LINE_SPACING_LATIN: float = 1.25
LINE_SPACING_INDIC: float = 1.3

# Print-safe hex colors
MATCH_BORDER_COLOR: str = "CCCCCC"
RULE_COLOR: str = "000000"
BOX_BORDER_COLOR: str = "333333"
HEADER_SHADE_COLOR: str = "F2F2F2"
SUBHEADER_SHADE_COLOR: str = "F7F7F7"


@dataclass(frozen=True)
class FontPreset:
    """Latin and complex-script Indic font families for a preset."""

    latin: str
    kannada: str
    hindi: str


FONT_PRESETS: dict[str, FontPreset] = {
    "classic_board": FontPreset(
        latin="Times New Roman",
        kannada="Tunga",
        hindi="Mangal",
    ),
    "modern_clean": FontPreset(
        latin="Calibri",
        kannada="Nirmala UI",
        hindi="Nirmala UI",
    ),
    "clear_print": FontPreset(
        latin="Arial",
        kannada="Nirmala UI",
        hindi="Nirmala UI",
    ),
    "compact": FontPreset(
        latin="Cambria",
        kannada="Tunga",
        hindi="Mangal",
    ),
}


@dataclass(frozen=True)
class LayoutSpec:
    """Margin and column geometry specification for a layout."""

    margin_inches: float
    two_column_body: bool
    col_space_twips: int


LAYOUT_SPECS: dict[str, LayoutSpec] = {
    "classic_board": LayoutSpec(
        margin_inches=0.7,
        two_column_body=False,
        col_space_twips=0,
    ),
    "modern_clean": LayoutSpec(
        margin_inches=0.65,
        two_column_body=False,
        col_space_twips=0,
    ),
    "compact_two_col": LayoutSpec(
        margin_inches=0.5,
        two_column_body=True,
        col_space_twips=TWO_COL_GAP_TWIPS,
    ),
}


def get_printable_width_twips(layout: str) -> int:
    """Return total printable width in twips inside left and right margins."""
    spec = LAYOUT_SPECS[layout]
    margin_twips = round(spec.margin_inches * TWIPS_PER_INCH)
    return A4_WIDTH_TWIPS - 2 * margin_twips


def get_body_column_width_twips(layout: str) -> int:
    """Return usable width in twips for a body column (single or half of 2-column)."""
    spec = LAYOUT_SPECS[layout]
    printable = get_printable_width_twips(layout)
    if spec.two_column_body:
        return (printable - spec.col_space_twips) // 2
    return printable


def compute_question_col_widths(layout: str, marks_style: str) -> list[int]:
    """Compute fixed column widths [Q.No, Body, (Marks)] in twips."""
    usable = get_body_column_width_twips(layout)
    if marks_style == "right_column":
        body_w = usable - QNO_COL_TWIPS - MARKS_COL_TWIPS
        return [QNO_COL_TWIPS, body_w, MARKS_COL_TWIPS]
    if marks_style == "inline":
        body_w = usable - QNO_COL_TWIPS
        return [QNO_COL_TWIPS, body_w]
    raise ValueError(f"Unsupported marks_style: {marks_style!r}")
