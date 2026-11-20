---
name: paperdiff-word-review
description: Use when reviewing, revising, comparing, or exporting a Word manuscript managed by PaperDiff Word.
---

# PaperDiff Word review

Use this skill when the user asks to revise a Word document managed by PaperDiff Word.

1. Prefer the `paperdiff_word` MCP tools when available. Call `paperdiff_word_locate` with the Word document workspace as `cwd`; otherwise resolve `<plugin-root>` and run `node <plugin-root>/scripts/cli.mjs locate` from the document workspace.
2. Use the returned `workingFile` and project metadata. Do not infer the path from the directory layout.
3. Edit the returned `workingFile`; do not assume it is `.paperdiff/work/current.html`.
4. Never edit the original `.docx` or its assets while PaperDiff Word review mode is active.
5. Edit only semantic text inside elements carrying `data-pd-id`; preserve block start/end comments and `data-pd-*` attributes.
6. Preserve the existing paper container and template style block.
7. For formulas, update the visible MathML and `data-pd-latex` together.
8. For images, use `data-pd-asset`; do not embed base64 data.
9. For tables, preserve row/column structure and `data-pd-cell` attributes.
10. Call `paperdiff_word_diff_summary` to inspect the current structured change summary.
11. The core plugin is MCP and Skill based. If optional lifecycle hooks are enabled, the Stop hook saves the current HTML and opens the review page.
12. Without optional hooks, call `paperdiff_word_checkpoint` before ending a revision turn, or run `node <plugin-root>/scripts/cli.mjs checkpoint "summary"` from the document workspace.
13. Do not write the original source. Final writeback is performed only after explicit user confirmation through PaperDiff’s local UI or export command.
14. If optional source-guard hooks are enabled, they fail closed: when a write cannot be verified as safe, treat it as denied.

When the user asks for the review page, run `node <plugin-root>/scripts/cli.mjs open` from the manuscript workspace.
