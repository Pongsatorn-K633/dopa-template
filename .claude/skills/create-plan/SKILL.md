---
name: create-plan
description: Generate or edit a Dopamichi trip itinerary from a natural-language request (e.g. "create me a Tokyo 1-day tour", "add a ramen lunch to day 2", "fix the hours on these cafes"), filling every column per the schema and researching real facts from the web. Use when the user wants to author, draft, expand, or correct a trip plan, day, or set of activities for the Dopamichi planner.
---

# Create / edit a trip plan

Turns a natural-language request into a structured Dopamichi itinerary — or
fills in / corrects an existing one — filling every itinerary column. Most
requests are **fill-up or change** operations on real places, so the core job is
to **act as a researcher**: verify each venue's facts against the live web before
writing a cell. The column meanings, allowed values, and formatting rules live
in **`columns.md`** (same folder) — read it first; it is the source of truth for
slots, priority, cost tiers, queue/booking, and the choice rule.

## Step 1 — Decide the mode, then gather essentials

This skill runs in two modes — detect which from the request:

- **Author** (new plan): "create me a Tokyo 1-day tour". Build from scratch.
- **Edit / fill-up** (existing plan): "add a ramen lunch to day 2", "fill in the
  empty Day 6 rows", "fix the hours on these cafes". Change an existing workbook.

For **edit / fill-up**, load the current plan as data *before* changing anything:

1. Identify the source workbook in `templates/input/` (ask if ambiguous).
2. Get its **current** rows by extracting it fresh — don't trust a possibly-stale
   `templates/output/<name>.json`:

   ```bash
   PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe extract_plan.py "templates/input/<name>.xlsx"
   ```

   Read the regenerated `templates/output/<name>.json` — that JSON is now your
   working copy.
3. Apply the requested change to **only** the targeted rows/days; copy every
   other activity through **verbatim** (the rebuild rewrites the whole file, so
   anything you drop is lost). "Fill-up" means filling the empty cells the
   QC report flagged, researching them per Step 4 — not re-authoring filled rows.

Only ask if the request is missing something that blocks the work; otherwise
infer sensible defaults and state them. For a new plan you need:
destination/region, number of days, dates or season, travel style/pace, budget
level, group size, and any must-do places.

## Step 2 — Build the structure

- One block per day. Put the day number in **A** on the day's first row only,
  and a catchy bilingual day theme in **B/C**.
- Order rows by ascending **Time**. A typical day flows:
  Admin & Services / Logistics → meals interspersed (Breakfast/Brunch/Lunch/
  AfternoonMeal/Dinner/LatenightMeal) → Activity 1..n (sightseeing & cafes) →
  Living (end-of-day rest).
- Use the real slot vocabulary and `Must/Recommend/Normal` priority from
  `columns.md`.

## Step 3 — Offer choices (the choice rule)

For meal slots and Activity 1–5, you may give **2–4 alternatives** as adjacent
rows with the **same slot**. Mark exactly **one** `Default? = Y` and the rest
`N`. Set **Time** only on the default row; alternatives inherit it. Never apply
the choice rule to Logistics, Living, Admin & Services, or Activity 6–8.

## Step 4 — Research each venue (act as the researcher)

This is the central step. For every real venue/activity row, look it up on the
web and fill cells from what you find — do not write from memory or guess. Use
`WebSearch` to find the place, then `WebFetch` the official site / Google Maps /
a reliable listing to confirm details. Run independent venues' lookups in
parallel.

**Research and fill these verifiable cells** (per `columns.md` rules):

- **Description (L/M)** — ground it in real facts about the place (what it's
  known for, signature dish, vibe), not generic filler.
- **Cost tier (N)** — map real menu prices / room rates to the ฿ scale; for
  transport, the actual fare.
- **queueTime + bookingPolicy (U/V)** — infer from reviews/booking pages; must
  be one of the 15 valid matrix combinations.
- **How to Book (W)** — the real platform/URL/app when booking applies.
- **Operating Hours (Z)** — from the official site or Maps listing.
- **Website / IG / FB / TT (AE/AB/AC/AD)** — the venue's real, well-formed
  `http(s)` URLs. Confirm the handle belongs to *this* venue.
- **Location (D)** — confirm the real `"City, District"`.

**Leave for the Google Maps API** (do not research/guess these — the admin pulls
them live): **Map URL (O)**, **Rating (Y)**, and **Category (X)**. Keep
`maps_api_call = Y` on these venue rows so the app fetches them.

Cite your sources to the user (a short source list per venue is enough). Keep
bilingual fields aligned (EN ↔ TH say the same thing).

## Step 5 — Never fabricate; flag the gaps

If the web does **not** confirm a value, leave that cell `null` — do not invent
hours, prices, links, or booking policies. Collect every such gap into a
**Research Gaps** list (venue, field, what you searched, why it's unresolved) so
a human can finish it. A flagged null is a success; a confident guess is a bug.
The same applies to non-venue rows (logistics/living/admin): leave venue cells
blank as `columns.md` dictates.

## Step 6 — Output

Build the plan as **JSON matching the extractor's schema** (the same shape
`extract_plan.py` emits — see `CLAUDE.md` "Extracted data model": every activity
key present, `null` when empty, bilingual fields as `{en, th}`, links grouped).
This is the intermediate form; keep it round-trippable.

Then turn that JSON into a real **`.xlsx` in `templates/input/`** so the plan
re-enters the pipeline like any source workbook. Write the JSON to a temp file
and run the writer through the venv with UTF-8 enabled:

```bash
PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe build_plan.py "<plan>.json" --sheet "<Sheet>"
```

`build_plan.py` is the inverse of `extract_plan.py`: it lays the JSON back into
the exact template grid (overview rows 2–3, highlights rows 4–11, reference date
row 13, itinerary header row 14, activities 15+, cols A–AE, booleans as Y/N) and
defaults the output to `templates/input/<name>.xlsx`. The round-trip is
verified byte-faithful.

**Confirm the path/filename with the user before writing** (it lands a real file
in `templates/input/`; don't overwrite an existing workbook without asking).
After writing, offer to run `/extract-plan` on it to generate the review
HTML/JSON and a QC pass.

**Editing an existing plan** — pass the full edited JSON (changed rows + every
untouched row carried through from Step 1) to the same `--out
templates/input/<name>.xlsx`. `build_plan.py` rewrites the **whole** workbook
from values, so the file stays clean and re-extractable, but any manual Excel
formatting/formulas and `{'COORD'}` cross-cell tokens are flattened to plain
values — fine for this template (the extractor reads values only). Since this
overwrites the source, state plainly that you're replacing it and confirm first.

Alongside the file, give:
- a short human-readable preview,
- the **Research Gaps** list from Step 5,
- a brief **sources** note per researched venue.
