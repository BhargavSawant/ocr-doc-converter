"""Pydantic v2 data models for exam papers, template configurations, and marks audits."""

from __future__ import annotations

from typing import Annotated, Literal, Union

from pydantic import BaseModel, Field, field_validator


class ExamHeader(BaseModel):
    """Metadata header for an exam paper."""

    school_name: str
    exam_title: str
    subject: str
    class_name: str
    max_marks: int = Field(gt=0)
    duration: str
    instructions: list[str] = Field(default_factory=list)


class SubPart(BaseModel):
    """Sub-question item within a standard question."""

    label: str
    text: str
    marks: int | float = Field(ge=0)


class StandardQuestion(BaseModel):
    """Standard numbered question, optionally containing sub-parts."""

    type: Literal["standard"] = "standard"
    num: str
    text: str
    sub_parts: list[SubPart] | None = None
    marks: int | float = Field(ge=0)

    @field_validator("num", mode="before")
    @classmethod
    def _coerce_num(cls, value: object) -> str:
        return str(value)


class MCQQuestion(BaseModel):
    """Multiple-choice question with exactly 4 options."""

    type: Literal["mcq"] = "mcq"
    num: str
    text: str
    options: list[str] = Field(min_length=4, max_length=4)
    marks: int | float = Field(ge=0)

    @field_validator("num", mode="before")
    @classmethod
    def _coerce_num(cls, value: object) -> str:
        return str(value)


class OrChoice(BaseModel):
    """One branch of an internal-choice OR question."""

    text: str
    marks: int | float = Field(ge=0)


class OrGroupQuestion(BaseModel):
    """Internal-choice question offering two mutually exclusive alternatives."""

    type: Literal["or_group"] = "or_group"
    num: str
    choices: list[OrChoice] = Field(min_length=2, max_length=2)

    @field_validator("num", mode="before")
    @classmethod
    def _coerce_num(cls, value: object) -> str:
        return str(value)


class MatchFollowingQuestion(BaseModel):
    """Match-the-following question with left and right columns."""

    type: Literal["match_following"] = "match_following"
    num: str
    prompt: str
    left_column: list[str] = Field(min_length=1)
    right_column: list[str] = Field(min_length=1)
    marks: int | float = Field(ge=0)

    @field_validator("num", mode="before")
    @classmethod
    def _coerce_num(cls, value: object) -> str:
        return str(value)


Question = Annotated[
    Union[
        StandardQuestion,
        MCQQuestion,
        OrGroupQuestion,
        MatchFollowingQuestion,
    ],
    Field(discriminator="type"),
]


class Section(BaseModel):
    """A logical section of the exam paper."""

    label: str
    title: str
    marks_note: str
    questions: list[Question]


class ExamData(BaseModel):
    """Complete structured representation of an exam paper."""

    header: ExamHeader
    sections: list[Section]


class TemplateConfig(BaseModel):
    """Formatting and layout configuration for the compiled .docx file."""

    layout: Literal["classic_board", "modern_clean", "compact_two_col"] = "classic_board"
    font_preset: Literal["classic_board", "modern_clean", "clear_print", "compact"] = (
        "classic_board"
    )
    font_size_pt: Literal[10, 11, 12] = 11
    marks_style: Literal["right_column", "inline"] = "right_column"
    mcq_grid: Literal["2x2", "vertical"] = "2x2"


class SectionAudit(BaseModel):
    """Marks breakdown for a single section."""

    label: str
    title: str
    marks_note: str
    calculated_marks: float
    question_count: int


class AuditResult(BaseModel):
    """Marks verification summary comparing section totals against header.max_marks."""

    declared_max_marks: int
    calculated_total_marks: float
    is_match: bool
    discrepancy: float
    section_breakdown: list[SectionAudit]
    warnings: list[str] = Field(default_factory=list)
