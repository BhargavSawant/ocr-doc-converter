"""Marks calculator and audit verifier for exam paper data."""

from __future__ import annotations

from exam_compiler.schemas import (
    AuditResult,
    ExamData,
    MatchFollowingQuestion,
    MCQQuestion,
    OrGroupQuestion,
    SectionAudit,
    StandardQuestion,
)


def _format_num(value: int | float) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def audit_marks(exam_data: ExamData) -> AuditResult:
    """Calculate total marks across all sections (counting only one branch of or_group) and compare to header.max_marks."""
    section_audits: list[SectionAudit] = []
    warnings: list[str] = []
    total_marks: float = 0.0

    for section in exam_data.sections:
        section_marks: float = 0.0
        for q in section.questions:
            if isinstance(q, StandardQuestion):
                section_marks += float(q.marks)
                if q.sub_parts:
                    sub_sum = sum(float(sp.marks) for sp in q.sub_parts)
                    if abs(sub_sum - float(q.marks)) > 1e-6:
                        warnings.append(
                            f"Section {section.label} Q{q.num}: sub_parts sum ({_format_num(sub_sum)}) "
                            f"differs from question marks ({_format_num(q.marks)})."
                        )
            elif isinstance(q, (MCQQuestion, MatchFollowingQuestion)):
                section_marks += float(q.marks)
            elif isinstance(q, OrGroupQuestion):
                choice_a_marks = float(q.choices[0].marks)
                choice_b_marks = float(q.choices[1].marks)
                section_marks += choice_a_marks
                if abs(choice_a_marks - choice_b_marks) > 1e-6:
                    warnings.append(
                        f"Section {section.label} Q{q.num} (or_group): unequal branch marks "
                        f"({_format_num(choice_a_marks)} vs {_format_num(choice_b_marks)}); "
                        f"counted first choice ({_format_num(choice_a_marks)})."
                    )

        section_marks = round(section_marks, 4)
        total_marks += section_marks
        section_audits.append(
            SectionAudit(
                label=section.label,
                title=section.title,
                marks_note=section.marks_note,
                calculated_marks=section_marks,
                question_count=len(section.questions),
            )
        )

    total_marks = round(total_marks, 4)
    declared = exam_data.header.max_marks
    discrepancy = round(total_marks - float(declared), 4)
    is_match = abs(discrepancy) < 1e-6

    if not is_match:
        warnings.append(
            f"Total calculated marks ({_format_num(total_marks)}) does not match "
            f"header.max_marks ({declared}); discrepancy = {_format_num(discrepancy)}."
        )

    return AuditResult(
        declared_max_marks=declared,
        calculated_total_marks=total_marks,
        is_match=is_match,
        discrepancy=discrepancy,
        section_breakdown=section_audits,
        warnings=warnings,
    )


def format_audit_report(audit: AuditResult) -> str:
    """Render a concise human-readable marks audit report."""
    lines = [
        "=== Marks Audit Report ===",
    ]
    for sec in audit.section_breakdown:
        lines.append(
            f"  Section {sec.label}: {sec.title} ({sec.marks_note}) -> "
            f"{_format_num(sec.calculated_marks)} marks ({sec.question_count} questions)"
        )

    status = "MATCH" if audit.is_match else "MISMATCH"
    lines.append(
        f"Total: {_format_num(audit.calculated_total_marks)} / {audit.declared_max_marks} "
        f"[{status}, discrepancy={_format_num(audit.discrepancy)}]"
    )
    if audit.warnings:
        lines.append("Warnings:")
        for w in audit.warnings:
            lines.append(f"  - {w}")
    return "\n".join(lines)
