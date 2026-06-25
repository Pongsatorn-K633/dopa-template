---
name: visualize-plan
description: Render a Dopamichi plan JSON into the two QC HTML review pages (.html cards view + .sheet.html spreadsheet-mimic), written under visualize/<source-folder>/. This is the ONLY step that produces HTML (/extract-plan no longer does). Use when the user wants to visualize, preview, or generate the HTML for a plan JSON — typically an extracted plan in templates/output/<stem>/ or an edited one in templates/update/<stem>-update/.
---

# Visualize a trip plan

Renders a plan **JSON** into the two self-contained HTML review pages, without
touching Excel. **This is the only step that produces HTML** — `/extract-plan`
emits JSON only, and `/create-plan` writes JSON + research-gaps; this skill turns
any plan JSON into HTML for a human QC pass.

It produces, into **`visualize/<source-folder>/`** at the repo root (where
`<source-folder>` is the JSON's parent folder name, so extracted and edited plans
never collide):
- **`<source-folder>.html`** — card view (choice groups render as a draggable
  carousel, red chips flag missing fields).
- **`<source-folder>.sheet.html`** — spreadsheet-mimic view (every column across
  the top, activity rows down, grouped day by day; overview rebuilt from the JSON).

The generated HTML is git-ignored (a derived artifact); the `visualize/` folder
is kept via `.gitkeep`. Re-run this skill on any machine to rebuild it.

## Usage

The skill takes a path to a plan **`.json`** (or its sibling **`.md`**, which is
resolved to the `<stem>.json` in the same folder). It accepts only `.json`/`.md`
— not `.xlsx`. Pass **`--visualize`** so the HTML lands in
`visualize/<source-folder>/` (the flag derives the subfolder from the JSON's
parent folder name); without it the renderer would write next to the JSON.

Run the renderer through the venv with UTF-8 enabled (the data contains Thai text
and emoji):

```bash
PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe render_plan.py "<path-to-plan>.json" --format html --visualize
```

Examples:

- Extracted plan: `render_plan.py "templates/output/Dopamichi/Dopamichi.json" --format html --visualize`
  → writes `visualize/Dopamichi/Dopamichi.html` and `…/Dopamichi.sheet.html`.
- Edited plan: `render_plan.py "templates/update/Dopamichi-update/Dopamichi.json" --format html --visualize`
  → writes `visualize/Dopamichi-update/Dopamichi.html` and `…/Dopamichi.sheet.html`.

## Steps

1. **Resolve the path.** If the user gives a bare name or a `.md`, point the
   renderer at the matching `.json`. If the file doesn't exist, say so and list
   the JSONs available under `templates/output/*/` and
   `templates/update/*-update/`.
2. **Render.** Run the command above (`--format html --visualize`). If the user
   also wants the Markdown refreshed, render it separately **without**
   `--visualize` (`--format md`), so the `.md` lands next to the JSON, not in
   `visualize/`.
3. **Report.** Give the user the paths to the generated `.html` (card view) and
   `.sheet.html` (spreadsheet view) under `visualize/<source-folder>/`.

## Notes

- `render_plan.py` reuses `extract_plan.py`'s HTML renderers, so the formats
  never drift. The `.sheet.html` overview block is rebuilt from the JSON (no
  worksheet needed).
- This skill only reads the JSON and writes HTML; it never edits the plan or
  writes Excel. To change the plan's data, use `/create-plan`.
- If the venv is missing, point to `README.md` setup.
