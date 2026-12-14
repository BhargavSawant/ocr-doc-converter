"""CLI runner to audit the sample fixture and compile all layout x font_preset combinations."""

from __future__ import annotations

import json
from pathlib import Path

from exam_compiler.audit import audit_marks, format_audit_report
from exam_compiler.compiler import compile_exam_docx
from exam_compiler.schemas import ExamData, TemplateConfig

LAYOUTS = ("classic_board", "modern_clean", "compact_two_col")
FONT_PRESETS = ("classic_board", "modern_clean", "clear_print", "compact")


def main() -> None:
    root = Path(__file__).resolve().parent
    fixture_path = root / "fixtures" / "sample_bilingual_exam.json"
    output_dir = root / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    raw_data = json.loads(fixture_path.read_text(encoding="utf-8"))
    exam_data = ExamData.model_validate(raw_data)

    audit = audit_marks(exam_data)
    print(format_audit_report(audit))
    print()

    print("Compiling .docx files across all layouts and font presets:")
    for layout in LAYOUTS:
        for font_preset in FONT_PRESETS:
            config = TemplateConfig(
                layout=layout,
                font_preset=font_preset,
                font_size_pt=11,
                marks_style="right_column",
                mcq_grid="2x2",
            )
            docx_bytes = compile_exam_docx(exam_data, config)
            out_file = output_dir / f"exam_{layout}_{font_preset}.docx"
            out_file.write_bytes(docx_bytes)
            print(f"  -> {out_file.relative_to(root)} ({len(docx_bytes):,} bytes)")


if __name__ == "__main__":
    main()
