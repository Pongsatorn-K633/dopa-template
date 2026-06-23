# dopa-template

Extract a Dopamichi trip plan from Excel into clean, LLM-ready JSON + Markdown.

## Setup

Requires **Python 3.10+**.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1        # PowerShell  (CMD: .\.venv\Scripts\activate.bat)
python -m pip install -r requirements.txt
```

> PowerShell execution-policy error? Run once:
> `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`

## Usage (step by step)

1. **Activate the environment** (once per terminal):

   ```powershell
   .\.venv\Scripts\Activate.ps1
   ```

2. **Add your Excel file** — drop any `.xlsx` into `templates/input/`. The file
   name and sheet name can be anything (the first sheet is used by default).

3. **Run the extractor** (no arguments = process every `.xlsx` in `templates/`):

   ```powershell
   python extract_plan.py
   ```

   It prints a summary per file, e.g.
   `OK [trip.xlsx · sheet 'Trip Rec 2']: 9 days, 123 activities (83 with issues)`.

4. **Get the outputs** in `templates/output/` — four files per input, named
   after the source file:

   - `<name>.json` — structured, precise → **feed this to the LLM**
   - `<name>.md` — human-readable
   - `<name>.html` — **QC review page; open in a browser** to spot
     incomplete/wrong data (red chips flag missing fields; choice groups show as
     a draggable carousel)
   - `<name>.sheet.html` — **spreadsheet view** mimicking the Excel: every
     column across the top, activity rows down, grouped day by day

5. **Review & fix** — open the `.html`, tick *"Show only activities with
   issues"*, fix the flagged entries in your Excel file, then re-run step 3.

### Targeting a specific file or sheet

```powershell
python extract_plan.py "templates\input\trip.xlsx" --sheet "Sheet Name" --out-dir "some\dir"
```

## Automated workflow (Claude Code)

This repo ships two skills and a QC subagent under `.claude/`:

| Component | Type | Invoke with | Does |
| --- | --- | --- | --- |
| `extract-plan` | skill | `/extract-plan` | Excel → JSON/MD/HTML, then runs the QC agent |
| `create-plan` | skill | `/create-plan` | Request → researched itinerary → a real `.xlsx` in `templates/input/` |
| `plan-qc-reviewer` | subagent | (auto, or ask) | Deep data-quality review → prioritized issue report |

> Skills appear in the `/` menu after starting a **fresh** Claude Code session.

The two skills are mirror images: `create-plan` authors a plan into Excel and
`extract-plan` reviews it back out, so the work loops between them.

`create-plan` writes Excel (not raw JSON) on purpose: the admin reads and edits a
spreadsheet far more easily, then re-runs `/extract-plan` on the same file to
regenerate the review. JSON is just the wire format the scripts pass between each
other — `build_plan.py` (plan JSON → `.xlsx`) is the byte-faithful inverse of
`extract_plan.py`.

### Extract + review a spreadsheet

1. **Drop your `.xlsx`** into `templates/input/`. The file name and sheet name
   can be anything (the first sheet is used by default).
2. **Run `/extract-plan`.** With no argument it extracts **every** plan in
   `templates/input/`. To target one when several are present, name it —
   `/extract-plan Tokyo` or `/extract-plan Tokyo.xlsx` both run
   `templates/input/Tokyo.xlsx` (the `.xlsx` is optional).
3. **It extracts each plan** to `templates/output/<name>.*` — `.json`
   (LLM-ready), `.md` (readable), `.html` (QC review page), and `.sheet.html`
   (spreadsheet-mimic view).
4. **The QC agent reviews it.** The `plan-qc-reviewer` subagent then writes a
   prioritized report to `templates/output/<name>.issues.md`, grouped by
   severity (blocker / should-fix / minor), and summarizes the findings.
5. **Fix at the source** — open the `.html` to spot flagged entries, correct
   them in your Excel file, then re-run step 2.

### Author or edit a plan

1. **Describe what you want.** Run `/create-plan` (or just say it in plain
   language). It works in two modes:
   - **Author** a new plan — *"create me a Tokyo 1-day tour"*.
   - **Edit / fill-up** an existing one — *"add a ramen lunch to day 2"*,
     *"fill in the empty Day 6 rows"*, *"fix the hours on these cafes"*. For an
     edit it first loads the current workbook's rows, then changes only what you
     asked and carries the rest through unchanged.
2. **It researches each venue.** Acting as a researcher, the skill looks up every
   real place on the web and fills the verifiable cells — operating hours, cost
   tier, queue/booking, how-to-book, website/IG/FB/TT links, and factual
   descriptions — from confirmed sources, following
   `.claude/skills/create-plan/columns.md` for every column. Only Map URL,
   rating, and category are left for the Google Maps API.
3. **It never guesses.** Any cell the web can't confirm is left blank and listed
   in a **Research Gaps** report, so you know exactly what still needs a human.
4. **It writes a real `.xlsx`** into `templates/input/`, confirming the filename
   first (and saying so before overwriting an existing one).
5. **Review it** — run `/extract-plan <name>` on the new file to generate the
   review JSON/HTML and a QC pass, exactly like any other spreadsheet above.

### Using the QC agent on its own

The `plan-qc-reviewer` subagent reviews an already-extracted plan without
re-running extraction. Ask Claude in plain language:

- *"Use the plan-qc-reviewer agent to review templates/output/Dopamichi.json"*
- *"QC the extracted plan"* / *"review the plan for incomplete or wrong data"*

It checks completeness, timeline order/overlaps, EN/TH consistency (incl. the
known column swap), geographic sanity, default-option uniqueness, and link
validity — then writes `templates/output/<name>.issues.md` and reports the
totals. It only reads and reports; it never edits your `.xlsx`.

> Prefer plain requests over manual setup — Claude routes *"extract and QC the
> plan"* to the right skill/agent automatically.
