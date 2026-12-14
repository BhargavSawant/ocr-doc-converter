# Project Continuity Log (`continuity.md`)

> **Git Tracking Notice:** This file MUST remain tracked in Git. **Do NOT add `continuity.md` to `.gitignore`.**

## Why This File Exists

This project (`ocr-doc-converter` / `exam-compiler`) is currently in the **planning and early development stage**, with substantial work ahead beyond the initial working prototype.

It is developed by the **same developer across multiple local machines/systems**, using AI coding agents that operate with separate, isolated contexts. Standard Git commits capture *what* lines changed, but rarely preserve the full *why*—the exact issue encountered, failed experiments, design rationale, and constraints discovered along the way.

This file serves as a **shared engineering logbook between AI agents across different systems and sessions**, ensuring seamless knowledge transfer so any agent picking up the repository can immediately understand why the codebase looks the way it does and continue without losing context.

---

## Mandatory Instructions for AI Agents

Every AI agent working on this repository MUST follow these rules automatically:

1. **Read Before Acting:** At the start of a new session (especially on a different machine or fresh context), read this file to catch up on the current project state, design decisions, and recent changes before modifying code.
2. **Update Automatically After Every Change (No Prompt Needed):** The user should **never** have to ask or remind you to update `continuity.md`. After making any change to the project (code, config, schema, tests, tooling, architecture, or planning docs), append a new entry to the **Change Log** below before finishing your response.
3. **Log Every Step in a Series of Changes:** If solving a single problem requires multiple iterations, debugging steps, partial fixes, or rollbacks, **record all changes made in that series**—including what failed, why it failed, and how the final solution resolved it. Recording dead ends prevents the next agent on another system from repeating them.
4. **Capture the "Why", Not Just the "What":** Write entries like a handoff note to another engineer/agent: *"We faced issue X, tried Y, hit Z, and solved it with W because..."*
5. **Append Chronologically:** Add new entries to the **bottom** of the Change Log using sequential numbering (`Entry 001`, `Entry 002`, ...) so multi-step debugging narratives read in order.
6. **Keep the Snapshot Fresh:** Whenever the project's phase, major architecture, or key milestones change, update the **Current Project Snapshot** section.

### Entry Template

Copy this structure for every new entry:

```markdown
### [Entry XXX] YYYY-MM-DD HH:MM — <Short descriptive title>
- **Stage / Area:** <Planning | Architecture | Feature | Bugfix | Refactor | Tooling | Docs>
- **Context / Problem Faced:** <What issue, error, or goal triggered this work>
- **Changes Made (Full Series):**
  1. <First change or attempt — include what happened / why it wasn't enough if applicable>
  2. <Second change or final fix — record every step in the series for the same problem>
- **Files Touched:** `<path/to/file1>`, `<path/to/file2>`
- **Reasoning / Trade-offs:** <Why this approach was chosen over alternatives>
- **Verification:** <Tests, commands, or manual checks run and their results>
- **Next Steps / Open Questions:** <Pending work, caveats, or things the next agent should know>
```

---

## Current Project Snapshot

- **Project Stage:** Planning & early prototype (initial `.docx` compiler verified working; full OCR-to-document pipeline and additional features still to be planned and built).
- **Current Working Components:**
  - `exam_compiler/`: Deterministic Python `.docx` exam paper compiler (`schemas.py`, `presets.py`, `ooxml.py`, `compiler.py`, `audit.py`).
  - `fixtures/sample_bilingual_exam.json`: Sample bilingual exam input fixture.
  - `run_test.py`: CLI runner that audits marks and compiles all 12 `layout × font_preset` `.docx` outputs into `output/`.
  - `tests/test_compiler.py`: Pytest suite verifying OOXML structure, pagination, and marks auditing.
- **Repository Baseline:** Clean Git history starting at `80f6c72 initial commit` on `main`.

---

## Change Log

### [Entry 001] 2026-12-14 22:22 — Create `continuity.md` cross-system agent logbook
- **Stage / Area:** Planning / Docs
- **Context / Problem Faced:** The initial `exam-compiler` prototype works locally, and the project is now in the planning stage with much more development ahead. Because the same developer will work across multiple local systems with different AI agent sessions, Git commit history alone will not preserve the detailed reasoning behind changes or multi-step debugging paths. Needed a persistent, self-explanatory logbook tracked in Git so agents across systems can automatically stay in sync.
- **Changes Made (Full Series):**
  1. Checked `.gitignore` to confirm Markdown files and `continuity.md` are not ignored.
  2. Created `continuity.md` at the repository root containing: the reason the file exists, mandatory self-updating instructions for AI agents (including logging full change series without requiring user reminders), a standardized entry template, a snapshot of the current project state, and this initial change entry.
- **Files Touched:** `continuity.md` (created)
- **Reasoning / Trade-offs:** Placed at the repository root and kept tracked in Git (explicitly not in `.gitignore`) so any clone on another system immediately includes the full decision log. Chose an append-only chronological log format with sequential entry IDs so related series of fixes read naturally from problem to resolution.
- **Verification:** Verified `continuity.md` is created at the project root, not ignored by `.gitignore`, and visible as an untracked file in `git status`.
- **Next Steps / Open Questions:** Commit and push `continuity.md` when ready so it is available on other machines. All subsequent AI agent sessions must automatically append an entry here after every change.
