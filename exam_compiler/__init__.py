"""Deterministic Python .docx exam paper compiler."""

from exam_compiler.audit import audit_marks, format_audit_report
from exam_compiler.compiler import compile_exam_docx
from exam_compiler.schemas import AuditResult, ExamData, TemplateConfig

__all__ = [
    "AuditResult",
    "ExamData",
    "TemplateConfig",
    "audit_marks",
    "compile_exam_docx",
    "format_audit_report",
]
