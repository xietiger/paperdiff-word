---
name: paperdiff-word-review
description: Use when reviewing, revising, comparing, or exporting a Word manuscript managed by PaperDiff Word.
---

# PaperDiff Word review

Use this skill when the user asks to revise a Word document managed by PaperDiff Word.

1. Call `paperdiff_word_locate` with the manuscript workspace as `cwd`, or omit it when the session working directory is already the manuscript workspace.
2. Use the returned `workingFile` and project metadata. Do not infer the path from the directory layout.
3. Edit the returned `workingFile`; do not assume it is `.paperdiff/work/current.html`.
4. Never edit the original `.docx` or its assets while PaperDiff Word review mode is active. The original stays read-only; export always writes a new DOCX.
5. Edit only semantic text inside elements carrying `data-pd-id`; preserve block start/end comments and `data-pd-*` attributes.
6. Preserve the existing paper container and template style block.
7. For formulas, update the visible MathML and `data-pd-latex` together.
8. For images, use `data-pd-asset`; do not embed base64 data.
9. For tables, preserve row/column structure and `data-pd-cell` attributes.
10. Call `paperdiff_word_diff_summary` to inspect the structured change summary of the current version.
11. A review version is saved automatically when the turn ends, and the review page opens in the browser unless the user disabled it. Call `paperdiff_word_checkpoint` when you want to save an intermediate version or a named checkpoint before the turn ends.
12. Use `paperdiff_word_review_url` when the user asks for the review link. The page compares a version with its parent side by side and highlights text, table, image, and formula changes.
13. Do not write the original source. Final writeback happens only after explicit user confirmation through the PaperDiff page or the export command.

## Working with the user

- Report the version id and the review URL after a checkpoint so the user can open the comparison directly.
- When the user asks for a change of style or template, keep the manuscript content and change only the template selection; do not restructure the document body.
- When the user asks to export, confirm which template is selected and that they approved the current version first.
