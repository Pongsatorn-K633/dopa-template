---
name: extract-plan
description: Extract Dopamichi trip plan(s) from Excel into JSON/MD/HTML and run a QC review. Use when the user wants to process, extract, or review a .xlsx trip plan in templates/input/, or says "extract and QC the plan".
---

# Extract + QC a trip plan

Runs the repo's extractor over the Excel plan(s) in `templates/input/`, then
delegates a data-quality review to the `plan-qc-reviewer` subagent.

The input file name and sheet name are arbitrary — only the `.xlsx` extension
matters, and the first sheet is used unless a sheet is specified.

## Steps

1. **Extract.** Run the extractor through the repo venv with UTF-8 enabled (the
   data contains Thai text and emoji). With no argument it auto-scans
   `templates/input/` for every `.xlsx`:

   ```bash
   PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe extract_plan.py
   ```

   To target one file (when `templates/input/` holds several), pass its name or
   path. **Resolve a bare filename against `templates/input/`** — the extractor
   treats its argument as a literal path relative to the repo root, so
   `Tokyo.xlsx` alone would be looked for at the root and fail; prepend
   `templates/input/` yourself. The `.xlsx` extension is optional in the user's
   request (add it if missing). A specific sheet is optional too:

   ```bash
   PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe extract_plan.py "templates/input/<file>.xlsx" --sheet "<Sheet>"
   ```

   So `/extract-plan Tokyo` and `/extract-plan Tokyo.xlsx` both run
   `templates/input/Tokyo.xlsx`. If the named file isn't found there, list the
   `.xlsx` files that *are* present and ask which one.

   Report the printed summary (file, sheet, day/activity/issue counts) for each
   processed workbook. Each plan gets its own folder `templates/output/<name>/`,
   with files named after the source stem: `<name>.json` (LLM-ready), `<name>.html`
   (QC review page — cards, with choice groups as a draggable carousel), and
   `<name>.sheet.html` (spreadsheet-mimic view: all columns across, rows down,
   day by day). Markdown isn't emitted — render it on demand with `render_plan.py
   --format md` if a human wants a plain-text plan.

2. **QC review.** For each extracted `templates/output/<name>/<name>.json`,
   launch the `plan-qc-reviewer` subagent (via the Agent tool) to produce a
   prioritized issue report at `templates/output/<name>/<name>.issues.md`. If
   multiple plans were extracted, run them in parallel.

3. **Summarize.** Present the combined result to the user: per-plan totals by
   severity, the top blockers, and the paths to the HTML review page, the
   spreadsheet-mimic page (`.sheet.html`), and the issues report. Mention that
   `/create-plan` can edit the plan from its JSON and `/visualize-plan` re-renders
   the HTML.

## Notes

- Do not edit the source `.xlsx`; this workflow only reads and reports.
- If `templates/input/` has no `.xlsx`, tell the user to drop a file there first.
- If the venv is missing, point to `README.md` setup.
