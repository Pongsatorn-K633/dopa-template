# CLAUDE.md

Guidance for Claude Code when working in this repo.

## What this repo does

Extracts a **Dopamichi trip plan** from an Excel template into clean, LLM-ready
JSON, then helps **QC the data** — the source spreadsheet often has incomplete
or wrong entries. The JSON is the only default output; the HTML QC review pages
and Markdown are derived from it **on demand** (HTML via `/visualize-plan`).

Pipeline (reverse / extract): `drop .xlsx in templates/input/` → run
`extract_plan.py` → a single `<stem>.json` lands in `templates/output/<stem>/` →
review the JSON (run `/visualize-plan` for HTML review pages) → fix the source
spreadsheet.

Pipeline (forward / edit): the extracted **JSON is the working format**.
`/create-plan` reads `templates/output/<stem>/<stem>.json`, duplicates it into
`templates/update/<stem>-update/<stem>-update.json` (named after the folder),
edits that copy (researching the
nulls), and writes the edited JSON + a `research-gaps.md` there — no Excel, no
HTML, no readable Markdown plan. `/visualize-plan` then renders the HTML from any
plan JSON via `render_plan.py --visualize`, into `visualize/<stem>/` (and
`render_plan.py --format md` renders the Markdown on demand, next to the JSON).

`build_plan.py` (the byte-faithful JSON → `.xlsx` inverse of `extract_plan.py`)
still exists for when a real workbook is needed, but it is **not** part of the
default create/visualize flow — the JSON in the update folder is the source of
truth.

## Environment

- Python 3.10+ in a venv at `.venv/` (deps in `requirements.txt`:
  openpyxl, pandas, xlrd, pyxlsb).
- **Windows console is cp874** — it cannot print Thai/emoji. ALWAYS set
  `PYTHONIOENCODING=utf-8 PYTHONUTF8=1` when running any script that prints
  plan text, and run via the venv interpreter `.venv/Scripts/python.exe`.

## Commands

The input filename and sheet name are **arbitrary** — only the `.xlsx`
extension matters, and the plan sheet is taken as the **first sheet** unless
`--sheet` is given. Run with no arguments to auto-scan `templates/input/` for
every `.xlsx` (Excel lock files `~$*.xlsx` are skipped); each plan's outputs go
to its own folder `templates/output/<stem>/`:

```bash
PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe extract_plan.py
```

Or target a specific file / folder:

```bash
... extract_plan.py "templates/input/<any-name>.xlsx"
... extract_plan.py "templates/input/<any-name>.xlsx" --sheet "<Sheet Name>"
```

Options: `--sheet <name>` (default: first sheet), `--out-dir <dir>` (the `<stem>`
subfolder is still created under it). Outputs **one file** into
`templates/output/<stem>/`:
- `<stem>.json` — structured, fixed-schema; **feed this to an LLM**

Neither HTML nor Markdown is emitted by the extractor — both are pure functions
of the JSON, rendered on demand by `render_plan.py` (HTML via `/visualize-plan`,
Markdown via `--format md`).

**Render from JSON (no Excel).** `render_plan.py` turns a plan JSON into the
Markdown and/or the two HTML pages, reusing `extract_plan.py`'s renderers (the
`.sheet.html` overview is rebuilt from the JSON). Markdown lands next to the
input JSON; HTML goes to `visualize/<source-folder>/` when `--visualize` is
passed (the subfolder mirrors the JSON's parent folder name, so extracted and
edited plans never collide). The generated HTML is git-ignored. Used by
`/visualize-plan` (html) and for on-demand Markdown (md):

```bash
... render_plan.py "templates/output/<stem>/<stem>.json" --format html --visualize   # -> visualize/<stem>/
... render_plan.py "templates/output/<stem>/<stem>.json" --format md                 # -> next to the JSON
```

## Layout

- `extract_plan.py` — the extractor (overview block + itinerary table; writes
  JSON only) and the shared Markdown/HTML renderers
- `render_plan.py` — renders a plan JSON → the two HTML pages and/or Markdown
  (imports `extract_plan.py`'s renderers so the formats never drift); no Excel.
  `--visualize` routes HTML to `visualize/<source-folder>/`
- `build_plan.py` — the inverse writer (plan JSON → `templates/input/<name>.xlsx`);
  reuses `extract_plan.py`'s column maps/row constants so the two never drift
- `templates/input/*.xlsx` — inputs
- `templates/output/<stem>/` — extracted artifacts: `<stem>.json` (+ the QC
  `<stem>.issues.md`), one folder per plan
- `templates/update/<stem>-update/` — `/create-plan`'s edited JSON + research-gaps
- `visualize/<stem>/`, `visualize/<stem>-update/` — `/visualize-plan`'s HTML
  (git-ignored; folder kept via `.gitkeep`)
- `requirements.txt`, `README.md`

## Extracted data model (JSON)

Top level: `overview`, `highlights[]`, `reference_date`, `days[]`.
- `day`: `{ day:int, name:{en,th}, activities:[] }`
- `activity`: **fixed schema — every key always present, `null` when empty**:
  `slot`, `is_default`(bool), `time`("HH:MM"), `duration_min`(int), `priority`,
  `location`, `name{en,th}`, `description{en,th}`, `cost`, `rating`, `category`,
  `operating_hours`, `queue_time`, `booking_policy`, `how_to_book`,
  `maps_api_call`(bool), `notes{en,th}`, `remark{en,th}`,
  `links{map,walking_route,ig,fb,tt,website}`.

## Source spreadsheet layout (for re-mapping)

- Row 1: overview headers (cols **B–V**). Row 2 = `Primary` values, Row 3 = `Details`.
- Rows 4–11: Highlight Place 1–8 (col B=name, C=description, F=level emoji).
- Row 13: Reference Date (value to the right of the label in col A).
The layout below is positional (column/row based) and independent of the file
name or sheet name.

- Row 14: itinerary header. Rows 15+: one activity per row.
  - Day number appears only on each day's **first** row (col A); cols B/C hold
    the day name EN/TH.
  - `{'COORD'}` tokens inside cells are cross-cell references, resolved at
    extract time (see `resolve_refs`).

## QC review workflow

After extracting, review `templates/output/<stem>/<stem>.json` (run
`/visualize-plan` first if you want the `.html` for a visual pass) and produce a
**prioritized issue report** grouped by severity
(blocker / should-fix / minor). For each issue give day, slot, activity name,
and the concrete problem. Checklist:

1. **Completeness** — the script already flags `no name / no time /
   no description / no map / no cost / no location` (see `activity_issues()`).
   Report counts and the worst offenders.
2. **Timeline** — within a day, `time` should be ascending; flag out-of-order
   entries and overlaps (a `time + duration_min` that runs past the next slot).
3. **EN/TH consistency** — both languages should be present for name/description;
   flag one-sided entries, and flag Thai text in `*_en` fields or English in
   `*_th` (the source's Logistic Guide EN/TH columns are swapped).
4. **Geographic sanity** — `location` should match the day's region; flag
   outliers (e.g. Hakuba rows filed under a Tokyo day).
5. **Defaults** — each food/option slot should have exactly one
   `is_default=true`; flag slots with zero or multiple defaults.
6. **Links** — map/website URLs should be well-formed `http(s)`.

## Conventions

- **Faithful extraction**: the script never silently "fixes" source data — it
  surfaces quirks (swaps, stray notes, misfiled rows) so a human decides.
- Run scripts through the venv interpreter with the UTF-8 env vars set.
- Extracted outputs live under `templates/output/<stem>/`; `/create-plan`'s
  edits live under `templates/update/<stem>-update/`.
- **Keep the docs in sync.** Whenever a skill or agent is **added, renamed, or
  removed** (anything under `.claude/skills/` or `.claude/agents/`), update — in
  the same change — both:
  1. `README.md` → the skills table (the `Reads`/`Writes` row), the matching
     **What each does** bullet, the count in "ships N skills…", and a
     step-by-step section if the workflow warrants one;
  2. `CLAUDE.md` → the **Automation layer** list.
  Likewise, if a script's outputs or CLI change, update the **Commands**, the
  output lists in both files, and the relevant `SKILL.md`. Treat the docs as part
  of the change, not a follow-up.

## Automation layer (skills & agents)

This repo formalizes the workflow as:
- **Skill** `.claude/skills/extract-plan/SKILL.md` — user-invokable
  `/extract-plan`. Runs the extractor over `templates/`, then delegates the
  review to the QC subagent and summarizes the result.
- **Skill** `.claude/skills/create-plan/SKILL.md` — user-invokable
  `/create-plan`. Authors **or edits** an itinerary from a natural-language
  request, filling every column per `.claude/skills/create-plan/columns.md` (the
  canonical column reference: meanings, allowed values, cost/queue/booking
  rules, and the slot choice rule), and writes the bilingual wording per
  `.claude/skills/create-plan/thai-style.md` (romanize all proper place/venue
  names in every Thai field, keep ญี่ปุ่น + food loanwords in Thai, cut filler;
  the admin may supply English only and Claude translates). Acts as a
  **researcher**: looks up each real
  venue on the web and fills verifiable cells (hours, cost tier, queue/booking,
  how-to-book, website/IG/FB/TT links, factual descriptions) from confirmed
  sources — leaving only Map URL, rating, and category for the Google Maps API,
  and leaving any unconfirmed cell `null` with a flagged research gap rather than
  guessing. **Works on the JSON**: for edits it reads
  `templates/output/<stem>/<stem>.json`, duplicates it to
  `templates/update/<stem>-update/<stem>-update.json`, and edits that copy; for new
  plans it authors the JSON straight into the update folder. **Files are named
  after their folder**: `templates/update/<stem>-update/<stem>-update.json` plus
  `<stem>-update.research-gaps.md` — no readable Markdown plan, no HTML, no
  `.xlsx` (readable views are rendered on demand from the JSON).
- **Skill** `.claude/skills/visualize-plan/SKILL.md` — user-invokable
  `/visualize-plan`. Renders a plan JSON (`.json`, or its sibling `.md`) into the
  two HTML pages (cards + spreadsheet-mimic) via `render_plan.py --format html
  --visualize`, into `visualize/<source-folder>/` with files named after that
  folder (e.g. `visualize/Dopamichi-update/Dopamichi-update.html`). The only step
  that produces HTML; the visual half that `/extract-plan` and `/create-plan`
  omit. Generated HTML is git-ignored.
- **Skill** `.claude/skills/build-plan/SKILL.md` — user-invokable `/build-plan`.
  Manual escape hatch: runs `build_plan.py` to turn a plan JSON back into a real
  `.xlsx` (byte-faithful inverse of `extract-plan`). Not part of the default JSON
  flow; confirms the output path first because the default would overwrite the
  original source workbook in `templates/input/`.
- **Subagent** `.claude/agents/plan-qc-reviewer.md` — performs the QC checklist
  above and writes `templates/output/<name>/<name>.issues.md` plus a summary.

CLAUDE.md is the always-loaded foundation (data model, layout, conventions);
the skill orchestrates the run; the agent does the deep review. The same work
can still be triggered conversationally ("extract and QC the plan").
