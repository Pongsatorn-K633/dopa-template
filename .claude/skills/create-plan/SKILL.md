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
slots, priority, cost tiers, queue/booking, and the choice rule. How the
Thai/English wording should *read* (romanize proper names, keep food loanwords in
Thai, cut filler, EN-only admin input → Claude translates) lives in the
**"Bilingual / Thai style"** section at the end of `columns.md` — follow it for
every bilingual field.

**The working format is JSON, not Excel.** This skill reads and writes the
extractor's plan JSON (the LLM-ready, fixed-schema form — every activity key
present, `null` when empty, bilingual fields as `{en, th}`, links grouped). It
does **not** produce an `.xlsx`, HTML, or a readable Markdown plan — the edited
JSON is the source of truth (plus a `research-gaps.md`), and `/visualize-plan`
renders the HTML separately (and `render_plan.py --format md` the Markdown).

## Step 1 — Decide the mode, then set up the working copy

This skill runs in two modes — detect which from the request:

- **Edit / fill-up** (existing plan): "add a ramen lunch to day 2", "fill in the
  empty Day 6 rows", "fix the hours on these cafes". Change an extracted plan.
- **Author** (new plan): "create me a Tokyo 1-day tour". Build from scratch.

The skill edits in an **update folder** so the extracted originals are never
touched. **Files are named after their folder** — the copy is
`templates/update/<stem>-update/<stem>-update.json`, where `<stem>` is the plan
name (e.g. `Dopamichi` → `templates/update/Dopamichi-update/Dopamichi-update.json`).

**Edit / fill-up** — start from the extracted JSON:

1. Find the plan's extracted JSON at `templates/output/<stem>/<stem>.json`
   (produced by `/extract-plan`). If it isn't there, run `/extract-plan` (or
   `extract_plan.py`) on the source workbook first, then read it. Ask which plan
   if `<stem>` is ambiguous.
2. **Duplicate it** into the update folder, creating the folder if needed, and
   **rename it to match the folder**:
   `templates/update/<stem>-update/<stem>-update.json` (e.g. `Dopamichi.json` →
   `Dopamichi-update/Dopamichi-update.json`). Edit **this copy** — leave
   `templates/output/<stem>/` untouched.
3. Apply the requested change to **only** the targeted activities/days; every
   other activity stays **verbatim**. "Fill-up" means filling the empty
   (`null`) cells the QC report flagged, researching them per Step 4 — not
   re-authoring already-filled activities.

**Author** — there is no source to read; build the plan JSON directly at
`templates/update/<stem>-update/<stem>-update.json` (pick a sensible `<stem>`
from the destination, e.g. `Tokyo` → `Tokyo-update/Tokyo-update.json`). Only ask if the request is missing something that
blocks the work; otherwise infer sensible defaults and state them. For a new
plan you need: destination/region, number of days, dates or season, travel
style/pace, budget level, group size, and any must-do places.

## Step 2 — Build the structure

- One block per day. The JSON `days[]` array carries `{ day, name:{en,th},
  activities:[] }`; put a catchy bilingual day theme in `name.en`/`name.th`.
- Order activities by ascending `time`. A typical day flows:
  Admin & Services / Logistics → meals interspersed (Breakfast/Brunch/Lunch/
  AfternoonMeal/Dinner/LatenightMeal) → Activity 1..n (sightseeing & cafes) →
  Living (end-of-day rest).
- Use the real slot vocabulary and `Must/Recommend/Normal` priority from
  `columns.md`.

## Step 3 — Offer choices (the choice rule)

For meal slots and Activity 1–5, you may give **2–4 alternatives** as adjacent
activities with the **same `slot`**. Mark exactly **one** `is_default = true`
and the rest `false`. Set `time` only on the default; alternatives leave it
`null` (they inherit it). Never apply the choice rule to Logistics, Living,
Admin & Services, or Activity 6–8.

## Step 4 — Research each venue (act as the researcher)

This is the central step. For every real venue/activity, look it up on the web
and fill fields from what you find — do not write from memory or guess. Use
`WebSearch` to find the place, then `WebFetch` the official site / Google Maps /
a reliable listing to confirm details. Run independent venues' lookups in
parallel.

**Research and fill these verifiable fields** (per `columns.md` rules):

- **`description{en,th}`** — ground it in real facts about the place (what it's
  known for, signature dish, vibe), not generic filler.
- **`cost`** — map real menu prices / room rates to the ฿ scale; for transport,
  the actual fare.
- **`queue_time` + `booking_policy`** — infer from reviews/booking pages; must
  be one of the 15 valid matrix combinations.
- **`how_to_book`** — the real platform/URL/app when booking applies.
- **`operating_hours`** — from the official site or Maps listing.
- **`links` (`website`/`ig`/`fb`/`tt`)** — the venue's real, well-formed
  `http(s)` URLs. Confirm the handle belongs to *this* venue.
- **`location`** — confirm the real `"City, District"`.

**Leave for the Google Maps API** (do not research/guess these — the admin pulls
them live): **`links.map`**, **`rating`**, and **`category`**. Keep
`maps_api_call = true` on these venue activities so the app fetches them. **Every
meal/food slot is a real venue, so set `maps_api_call = true` for all of them** —
Breakfast, Brunch, Lunch, AfternoonMeal, Dinner, LatenightMeal (and real
sightseeing/cafe `Activity` rows); only Logistics / Living / Admin & Services
action rows leave it blank.

Cite your sources to the user (a short source list per venue is enough). Keep
bilingual fields aligned (EN ↔ TH say the same thing), and write the wording per
the **"Bilingual / Thai style"** section of `columns.md`: proper place/venue
names stay in Latin in both languages
(translate only the generic/action words around them), naturalized Thai words and
food/culture loanwords stay Thai, and both languages read tight (no filler). The
admin may supply English only — generate the Thai from it.

## Step 5 — Never fabricate; flag the gaps

If the web does **not** confirm a value, leave that field `null` — do not invent
hours, prices, links, or booking policies. Collect every such gap into a
**Research Gaps** list (venue, field, what you searched, why it's unresolved) so
a human can finish it. A flagged null is a success; a confident guess is a bug.
The same applies to non-venue activities (logistics/living/admin): leave venue
fields `null` as `columns.md` dictates.

## Step 6 — Output (JSON + research-gaps, no HTML, no Markdown plan, no xlsx)

Write two files into `templates/update/<stem>-update/`, **both named after the
folder**:

1. **`<stem>-update.json`** — the full edited plan, matching the extractor's
   schema (the same shape `extract_plan.py` emits — see `CLAUDE.md` "Extracted
   data model"). For edits, this is the carried-through copy from Step 1 with the
   targeted activities changed; nothing else dropped. Keep it round-trippable.
   This is the source of truth.
2. **`<stem>-update.research-gaps.md`** — the **Research Gaps** list from Step 5
   plus a brief **sources** note per researched venue and a short changelog of
   what you added/changed. Author this one yourself.

Do **not** generate a readable plan `.md`, `.html`/`.sheet.html`, or an `.xlsx`
here. After writing, give the user a short preview and offer to run
**`/visualize-plan templates/update/<stem>-update/<stem>-update.json`** for the
HTML review pages (or `render_plan.py --format md` if they want a readable
Markdown).

## Notes

- The JSON is the only data artifact this skill produces; readable views (md,
  html) are rendered on demand from it via `render_plan.py` — so they never
  drift from the JSON.
- The edited JSON lives only under `templates/update/`; the extracted originals
  under `templates/output/<stem>/` are read-only here.
