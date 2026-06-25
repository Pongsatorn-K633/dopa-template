---
name: build-plan
description: Build a real Excel .xlsx from a Dopamichi plan JSON (the inverse of extract-plan). Use when the user wants to turn an edited/extracted plan JSON back into a spreadsheet — e.g. to hand someone an .xlsx or to round-trip an updated plan back through /extract-plan. This is a manual escape hatch; the default flow stays on JSON.
---

# Build a plan .xlsx from JSON

Turns a plan **JSON** (the extractor's schema) back into a real `.xlsx` by
running `build_plan.py`, the byte-faithful inverse of `extract_plan.py`. It lays
the JSON values into the exact template grid (overview rows 2–3, highlights rows
4–11, reference date row 13, itinerary header row 14, activities 15+, cols A–AE,
booleans as Y/N), reusing `extract_plan.py`'s column maps so the two never drift.

This is a **manual tool**, not part of the default pipeline — the JSON is the
source of truth (`extract-plan` → `create-plan` → `visualize-plan` all stay on
JSON). Reach for it only when a real workbook is genuinely needed.

## Step 1 — Find the source JSON

Resolve which plan JSON to build from (ask if ambiguous):
- An edited plan: `templates/update/<stem>-update/<stem>-update.json` (named
  after the folder).
- An extracted plan: `templates/output/<stem>/<stem>.json`.

The argument must be a `.json`. If the user names a bare plan, look in those two
locations.

## Step 2 — Decide the output path, and DON'T clobber the source

**Important:** `build_plan.py`'s default `--out` is derived from the JSON's
`source_file` (falling back to the overview title, then the JSON stem) as
`templates/input/<that-name>.xlsx`. For an *extracted* plan that resolves to the
**original source workbook** — running with no `--out` would **overwrite it**.

So always choose `--out` deliberately and confirm with the user before writing:
- To produce a fresh workbook without touching the original, write to a new name,
  e.g. `templates/input/<stem>-update.xlsx`.
- Only write back over `templates/input/<stem>.xlsx` if the user explicitly wants
  to replace the original — state plainly that you're overwriting it and confirm.

Never overwrite an existing `.xlsx` without asking first.

## Step 3 — Build it

Run through the venv with UTF-8 enabled (the data contains Thai text and emoji):

```bash
PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe build_plan.py "<path-to-plan>.json" --out "templates/input/<name>.xlsx" --sheet "<Sheet>"
```

- `--out` — the target `.xlsx` (see Step 2; pass it explicitly).
- `--sheet` — worksheet name (default: `Trip Plan`).

Report the printed summary (`OK: wrote <path> (N days, M activities)`).

## Step 4 — Offer the next step

Since the output lands in `templates/input/`, it re-enters the pipeline like any
source workbook. Offer to run **`/extract-plan <name>`** on it to regenerate the
JSON + HTML review and a QC pass.

## Notes

- `build_plan.py` rewrites the **whole** workbook from values: manual Excel
  formatting/formulas and `{'COORD'}` cross-cell tokens are flattened to plain
  values. That's fine for this template (the extractor reads values only).
- The round-trip JSON → `.xlsx` → JSON is verified byte-faithful.
- If the venv is missing, point to `README.md` setup.
