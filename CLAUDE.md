# CLAUDE.md

Guidance for Claude Code when working in this repo.

## What this repo does

Extracts a **Dopamichi trip plan** from an Excel template into clean, LLM-ready
JSON plus human review formats (Markdown + an HTML QC page), then helps **QC the
data** — the source spreadsheet often has incomplete or wrong entries.

Pipeline (reverse / extract): `drop .xlsx in templates/input/` → run
`extract_plan.py` → review the generated `.html`/`.json` → fix the source
spreadsheet.

Pipeline (forward / author): natural-language request → `/create-plan` (research
+ author JSON) → `build_plan.py` writes a real `.xlsx` into `templates/input/` →
feeds straight back into the extract pipeline above. `build_plan.py` is the
byte-faithful inverse of `extract_plan.py`.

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
every `.xlsx` (Excel lock files `~$*.xlsx` are skipped); outputs go to
`templates/output/`:

```bash
PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe extract_plan.py
```

Or target a specific file / folder:

```bash
... extract_plan.py "templates/input/<any-name>.xlsx"
... extract_plan.py "templates/input/<any-name>.xlsx" --sheet "<Sheet Name>"
```

Options: `--sheet <name>` (default: first sheet), `--out-dir <dir>`.
Outputs four files per input (all named after the source `<stem>`):
- `<stem>.json` — structured, fixed-schema; **feed this to an LLM**
- `<stem>.md` — human-readable
- `<stem>.html` — self-contained QC review page (cards; choice groups render as
  a draggable carousel; red chips flag missing fields)
- `<stem>.sheet.html` — spreadsheet-mimic view: every column across the top,
  activity rows down, grouped day by day (exact Excel layout)

## Layout

- `extract_plan.py` — the extractor (overview block + itinerary table)
- `build_plan.py` — the inverse writer (plan JSON → `templates/input/<name>.xlsx`);
  reuses `extract_plan.py`'s column maps/row constants so the two never drift
- `templates/input/*.xlsx` — inputs
- `templates/output/` — generated artifacts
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

After extracting, review `templates/output/<stem>.json` (use the `.html` for a
visual pass) and produce a **prioritized issue report** grouped by severity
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
- Generated outputs live under `templates/output/`.

## Automation layer (skills & agents)

This repo formalizes the workflow as:
- **Skill** `.claude/skills/extract-plan/SKILL.md` — user-invokable
  `/extract-plan`. Runs the extractor over `templates/`, then delegates the
  review to the QC subagent and summarizes the result.
- **Skill** `.claude/skills/create-plan/SKILL.md` — user-invokable
  `/create-plan`. Authors **or edits** an itinerary from a natural-language
  request, filling every column per `.claude/skills/create-plan/columns.md` (the
  canonical column reference: meanings, allowed values, cost/queue/booking
  rules, and the slot choice rule). Acts as a **researcher**: looks up each real
  venue on the web and fills verifiable cells (hours, cost tier, queue/booking,
  how-to-book, website/IG/FB/TT links, factual descriptions) from confirmed
  sources — leaving only Map URL, rating, and category for the Google Maps API,
  and leaving any unconfirmed cell `null` with a flagged research gap rather than
  guessing. Emits the plan as schema JSON, then runs `build_plan.py` to write a
  real `.xlsx` into `templates/input/` (round-trippable into `extract-plan`).
  This is the forward direction (request → plan); `extract-plan` is the reverse
  (Excel → JSON).
- **Subagent** `.claude/agents/plan-qc-reviewer.md` — performs the QC checklist
  above and writes `templates/output/<name>.issues.md` plus a summary.

CLAUDE.md is the always-loaded foundation (data model, layout, conventions);
the skill orchestrates the run; the agent does the deep review. The same work
can still be triggered conversationally ("extract and QC the plan").
