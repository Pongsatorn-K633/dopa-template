---
name: extract-plan
description: Extract Dopamichi trip plan(s) from Excel into JSON (only) and run a QC review. Use when the user wants to process, extract, or review a .xlsx trip plan in templates/input/, or says "extract and QC the plan". HTML is NOT produced here — render it separately with /visualize-plan.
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
   processed workbook. Each plan gets its own folder `templates/output/<name>/`
   containing a single artifact: **`<name>.json`** (LLM-ready). HTML and Markdown
   are **not** emitted here — they are derived from the JSON on demand:
   `/visualize-plan` renders the HTML (into `visualize/<name>/`) and
   `render_plan.py --format md` the Markdown.

2. **QC review.** For each extracted `templates/output/<name>/<name>.json`,
   launch the `plan-qc-reviewer` subagent (via the Agent tool) to produce a
   prioritized issue report at `templates/output/<name>/<name>.issues.md`. If
   multiple plans were extracted, run them in parallel.

3. **Summarize.** Present the combined result to the user: per-plan totals by
   severity, the top blockers, and the paths to the JSON and the issues report
   (`templates/output/<name>/`). No HTML exists yet — tell the user to run
   `/visualize-plan templates/output/<name>/<name>.json` to generate the review
   pages (they land in `visualize/<name>/`), and that `/create-plan` can edit the
   plan from its JSON.

## Notes

- Do not edit the source `.xlsx`; this workflow only reads and reports.
- If `templates/input/` has no `.xlsx`, tell the user to drop a file there first.
- If the venv is missing, point to `README.md` setup.
