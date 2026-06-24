"""
Extract a Dopamichi trip plan from the Excel template into clean, LLM-ready
formats (JSON + Markdown).

Why this exists:
- Raw .xlsx loses precision for an LLM: day numbers appear only on each day's
  first row, times are stored as serial/time objects, some cells hold embedded
  JSON, blanks are ambiguous, and emojis break naive console output.
- This script normalizes all of that into a faithful, structured representation.

Usage:
    python extract_plan.py templates/Dopamichi.xlsx
    python extract_plan.py templates/Dopamichi.xlsx --sheet "Trip Rec 2" --out-dir templates
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


# --- Column maps (1-based), keyed to the template layout -------------------

# Itinerary table columns (header on row 14).
ITINERARY_COLS = {
    "day": 1,
    "name_en": 2,
    "name_th": 3,
    "location": 4,
    "slot": 5,
    "is_default": 6,
    "time": 7,
    "duration_min": 8,
    "priority": 9,
    "activity_en": 10,
    "activity_th": 11,
    "description_en": 12,
    "description_th": 13,
    "cost": 14,
    "map_url": 15,
    "walking_route_url": 16,
    "extra_notes_en": 17,
    "extra_notes_th": 18,
    "important_remark_en": 19,
    "important_remark_th": 20,
    "queue_time": 21,
    "booking_policy": 22,
    "how_to_book": 23,
    "category": 24,
    "rating": 25,
    "operating_hours": 26,
    "maps_api_call": 27,
    "ig_link": 28,
    "fb_link": 29,
    "tt_link": 30,
    "website_link": 31,
}

# Overview block columns (header on row 1, values on row 2 = Primary,
# extended notes on row 3 = Details). Per the canonical template this block
# starts at column B (see columns.md), i.e. Title=B(2) .. Queue Guide TH=V(22).
OVERVIEW_COLS = {
    "title": 2,
    "description": 3,
    "available_period": 4,
    "recommended_period": 5,
    "levels": 6,
    "area_code": 7,
    "cover_images": 8,
    "available_airports": 9,   # embedded JSON
    "car_rental": 10,          # embedded JSON / flag
    "arrival_to_first_act_hrs": 11,
    "arrival_to_departure_airport_hrs": 12,
    "logistic_guide_en": 13,
    "logistic_guide_th": 14,
    "accommodation_guide_en": 15,
    "accommodation_guide_th": 16,
    "food_guide_en": 17,
    "food_guide_th": 18,
    "remark_en": 19,
    "remark_th": 20,
    "queue_guide_en": 21,
    "queue_guide_th": 22,
}

# Human-readable header labels for the overview columns, in B..V order. Used by
# the JSON-driven sheet renderer (render_overview_table_from_data) so a sheet
# view can be rebuilt from the extracted JSON alone, without the source
# worksheet. Mirrors the canonical template's row-1 headers.
OVERVIEW_LABELS = {
    "title": "Title",
    "description": "Description",
    "available_period": "Available Period",
    "recommended_period": "Recommended Period",
    "levels": "Levels",
    "area_code": "Area Code",
    "cover_images": "Cover Images",
    "available_airports": "Available Airports",
    "car_rental": "Car Rental",
    "arrival_to_first_act_hrs": "Arrival to First Activity (hrs)",
    "arrival_to_departure_airport_hrs": "Arrival to Departure Airport (hrs)",
    "logistic_guide_en": "Logistic Guide EN",
    "logistic_guide_th": "Logistic Guide TH",
    "accommodation_guide_en": "Accommodation Guide EN",
    "accommodation_guide_th": "Accommodation Guide TH",
    "food_guide_en": "Food Guide EN",
    "food_guide_th": "Food Guide TH",
    "remark_en": "Remark EN",
    "remark_th": "Remark TH",
    "queue_guide_en": "Queue Guide EN",
    "queue_guide_th": "Queue Guide TH",
}

# Columns whose string values may contain embedded JSON.
JSON_FIELDS = {"available_airports", "car_rental"}

ROW_PRIMARY = 2
ROW_DETAILS = 3
ROW_HIGHLIGHT_FIRST = 4
ROW_HIGHLIGHT_LAST = 11
ROW_REFERENCE_DATE = 13
ROW_ITINERARY_HEADER = 14
ROW_ITINERARY_FIRST = 15


def clean(value):
    """Normalize a cell value: trim strings, drop placeholders, format times."""
    if value is None:
        return None
    if isinstance(value, (dt.datetime,)):
        return value.isoformat()
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    if isinstance(value, str):
        s = value.strip()
        if s in ("", "-"):
            return None
        return s
    return value


def maybe_json(value):
    """Parse a string that looks like JSON; otherwise return it unchanged."""
    if not isinstance(value, str):
        return value
    s = value.strip()
    if s[:1] in ("{", "["):
        try:
            return json.loads(s)
        except json.JSONDecodeError:
            return value  # keep raw if it isn't valid JSON
    return value


# Cross-cell reference tokens embedded in text, e.g. "Accommodation Guide {'M2'}".
TOKEN_RE = re.compile(r"\{'?([A-Z]{1,3}[0-9]{1,4})'?\}")


def resolve_refs(text: str, ws: Worksheet) -> str:
    """Replace {'COORD'} tokens with the value of the referenced cell."""
    def sub(match):
        ref = clean(ws[match.group(1)].value)
        return "" if ref is None else str(ref)
    return TOKEN_RE.sub(sub, text)


def cell(ws: Worksheet, row: int, col: int):
    value = clean(ws.cell(row=row, column=col).value)
    if isinstance(value, str) and "{" in value:
        value = resolve_refs(value, ws)
    return value


def extract_overview(ws: Worksheet) -> dict:
    overview = {}
    for field, col in OVERVIEW_COLS.items():
        primary = cell(ws, ROW_PRIMARY, col)
        details = cell(ws, ROW_DETAILS, col)
        if field in JSON_FIELDS:
            primary = maybe_json(primary)
            details = maybe_json(details)
        if primary is None and details is None:
            continue
        if details is None:
            overview[field] = primary
        else:
            overview[field] = {"primary": primary, "details": details}
    return overview


def extract_highlights(ws: Worksheet) -> list[dict]:
    highlights = []
    for row in range(ROW_HIGHLIGHT_FIRST, ROW_HIGHLIGHT_LAST + 1):
        name = cell(ws, row, OVERVIEW_COLS["title"])          # col D
        desc = cell(ws, row, OVERVIEW_COLS["description"])    # col E
        level = cell(ws, row, OVERVIEW_COLS["levels"])        # col H
        if name is None and desc is None:
            continue
        highlights.append({"name": name, "description": desc, "level": level})
    return highlights


def last_data_row(ws: Worksheet) -> int:
    last = ROW_ITINERARY_FIRST
    for row in range(ROW_ITINERARY_FIRST, ws.max_row + 1):
        if any(
            ws.cell(row=row, column=c).value not in (None, "")
            for c in range(1, ws.max_column + 1)
        ):
            last = row
    return last


def yn_to_bool(value):
    """Y/N flag -> bool; anything else (blank) -> None."""
    if value == "Y":
        return True
    if value == "N":
        return False
    return None


def to_int(value):
    """Coerce numeric-ish values to int; leave others untouched; None stays None."""
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, str) and value.strip().lstrip("-").isdigit():
        return int(value.strip())
    return value


def _bilingual(ws: Worksheet, row: int, en_field: str, th_field: str) -> dict:
    return {
        "en": cell(ws, row, ITINERARY_COLS[en_field]),
        "th": cell(ws, row, ITINERARY_COLS[th_field]),
    }


def row_is_empty(ws: Worksheet, row: int) -> bool:
    """True when a row holds no activity content.

    Only activity columns (location .. website_url) count; the day-level
    name columns are ignored so stray notes there don't create empty rows.
    """
    return all(
        cell(ws, row, col) is None
        for col in range(ITINERARY_COLS["location"], ITINERARY_COLS["website_link"] + 1)
    )


def extract_activity(ws: Worksheet, row: int) -> dict:
    """Build one activity with a FIXED grouped schema (same keys every row)."""
    C = ITINERARY_COLS
    return {
        "slot": cell(ws, row, C["slot"]),
        "is_default": yn_to_bool(cell(ws, row, C["is_default"])),
        "time": cell(ws, row, C["time"]),
        "duration_min": to_int(cell(ws, row, C["duration_min"])),
        "priority": cell(ws, row, C["priority"]),
        "location": cell(ws, row, C["location"]),
        "name": _bilingual(ws, row, "activity_en", "activity_th"),
        "description": _bilingual(ws, row, "description_en", "description_th"),
        "cost": cell(ws, row, C["cost"]),
        "rating": cell(ws, row, C["rating"]),
        "category": cell(ws, row, C["category"]),
        "operating_hours": cell(ws, row, C["operating_hours"]),
        "queue_time": cell(ws, row, C["queue_time"]),
        "booking_policy": cell(ws, row, C["booking_policy"]),
        "how_to_book": cell(ws, row, C["how_to_book"]),
        "maps_api_call": yn_to_bool(cell(ws, row, C["maps_api_call"])),
        "notes": _bilingual(ws, row, "extra_notes_en", "extra_notes_th"),
        "remark": _bilingual(ws, row, "important_remark_en", "important_remark_th"),
        "links": {
            "map": cell(ws, row, C["map_url"]),
            "walking_route": cell(ws, row, C["walking_route_url"]),
            "ig": cell(ws, row, C["ig_link"]),
            "fb": cell(ws, row, C["fb_link"]),
            "tt": cell(ws, row, C["tt_link"]),
            "website": cell(ws, row, C["website_link"]),
        },
    }


def extract_itinerary(ws: Worksheet) -> list[dict]:
    """Group activity rows into days, forward-filling the day number/title."""
    days: list[dict] = []
    current_day: dict | None = None
    end = last_data_row(ws)

    for row in range(ROW_ITINERARY_FIRST, end + 1):
        day_num = ws.cell(row=row, column=ITINERARY_COLS["day"]).value

        # A new day starts whenever column A has a (numeric) day marker.
        if isinstance(day_num, (int, float)):
            current_day = {
                "day": int(day_num),
                "name": _bilingual(ws, row, "name_en", "name_th"),
                "activities": [],
            }
            days.append(current_day)

        if row_is_empty(ws, row):
            continue
        if current_day is None:
            current_day = {"day": None, "name": {"en": None, "th": None}, "activities": []}
            days.append(current_day)
        current_day["activities"].append(extract_activity(ws, row))

    return days


def reference_date(ws: Worksheet):
    """The Reference Date value sits in row 13 to the right of its label in
    column A; return the first non-empty value found there."""
    for col in range(2, OVERVIEW_COLS["queue_guide_th"] + 1):
        val = cell(ws, ROW_REFERENCE_DATE, col)
        if val is not None:
            return val
    return None


def load_worksheet(path: Path, sheet: str | None) -> Worksheet:
    wb = load_workbook(path, data_only=True)
    return wb[sheet] if sheet else wb[wb.sheetnames[0]]


def extract(ws: Worksheet, source_file: str) -> dict:
    return {
        "source_file": source_file,
        "sheet": ws.title,
        "overview": extract_overview(ws),
        "highlights": extract_highlights(ws),
        "reference_date": reference_date(ws),
        "days": extract_itinerary(ws),
    }


# --- Markdown rendering (human/LLM readable) -------------------------------

def _field(label: str, value) -> list[str]:
    if value is None:
        return []
    if isinstance(value, dict) and set(value) == {"primary", "details"}:
        out = [f"**{label}:** {value['primary']}"]
        details = value["details"]
        if isinstance(details, (dict, list)):
            out += ["  - _Details:_", "```json",
                    json.dumps(details, ensure_ascii=False, indent=2), "```"]
        elif details is not None:
            out.append(f"  - _Details:_ {details}")
        return out
    if isinstance(value, (dict, list)):
        return [f"**{label}:**", "```json", json.dumps(value, ensure_ascii=False, indent=2), "```"]
    return [f"**{label}:** {value}"]


def to_markdown(data: dict) -> str:
    md: list[str] = []
    ov = data["overview"]
    title = ov.get("title")
    title_str = title["primary"] if isinstance(title, dict) else title
    md.append(f"# {title_str or 'Trip Plan'}")
    md.append("")
    if data.get("reference_date"):
        md.append(f"_Reference dates: {data['reference_date']}_")
        md.append("")

    md.append("## Overview")
    for field in OVERVIEW_COLS:
        if field == "title":
            continue
        md.extend(_field(field.replace("_", " ").title(), ov.get(field)))
    md.append("")

    if data["highlights"]:
        md.append("## Highlights")
        for h in data["highlights"]:
            lvl = f" {h['level']}" if h.get("level") else ""
            md.append(f"- **{h['name']}**{lvl}: {h.get('description') or ''}".rstrip())
        md.append("")

    md.append("## Itinerary")
    for day in data["days"]:
        name = day["name"]["en"] or ""
        name_th = f" / {day['name']['th']}" if day["name"]["th"] else ""
        md.append(f"\n### Day {day['day']} — {name}{name_th}".rstrip(" —"))
        for a in day["activities"]:
            time = a["time"] or ""
            slot = a["slot"] or ""
            dur = f" (+{a['duration_min']}m)" if a["duration_min"] else ""
            default = " ⭐default" if a["is_default"] else ""
            title = a["name"]["en"] or a["location"] or ""
            md.append(f"- **{time} · {slot}{dur}** — {title}{default}".replace("  ", " "))
            if a["name"]["th"]:
                md.append(f"  - TH: {a['name']['th']}")
            if a["location"]:
                md.append(f"  - Location: {a['location']}")
            if a["description"]["en"]:
                md.append(f"  - {a['description']['en']}")
            if a["cost"]:
                md.append(f"  - Cost: {a['cost']}")
            if a["links"]["map"]:
                md.append(f"  - Map: {a['links']['map']}")
            if a["notes"]["en"]:
                md.append(f"  - Notes: {a['notes']['en']}")
            if a["remark"]["en"]:
                md.append(f"  - Remark: {a['remark']['en']}")
            if a["queue_time"]:
                md.append(f"  - Queue: {a['queue_time']}")
            if a["booking_policy"]:
                md.append(f"  - Booking: {a['booking_policy']}")
    md.append("")
    return "\n".join(md)


# --- HTML review page (QC view: surfaces gaps & suspicious data) -----------

FOOD_SLOTS = {"Lunch", "Dinner", "Brunch", "Breakfast", "LatenightMeal", "AfternoonMeal"}

# Slots whose adjacent repeats are user "choices" (see columns.md). When two or
# more of the same choosable slot sit next to each other in a day, they are
# alternatives the user picks between — rendered as a draggable carousel.
CHOICE_SLOTS = {
    "Breakfast", "Brunch", "Lunch", "AfternoonMeal", "Dinner", "LatenightMeal",
    "Activity 1", "Activity 2", "Activity 3", "Activity 4", "Activity 5",
}
THAI_RE = re.compile(r"[฀-๿]")


def group_choices(activities: list[dict]) -> list[tuple[str, list[dict]]]:
    """Split a day's activities into ('single', [a]) and ('choice', [a, a, ...])
    runs. A 'choice' run is 2+ consecutive activities sharing a choosable slot."""
    groups: list[tuple[str, list[dict]]] = []
    i, n = 0, len(activities)
    while i < n:
        slot = activities[i]["slot"]
        if slot in CHOICE_SLOTS:
            j = i + 1
            while j < n and activities[j]["slot"] == slot:
                j += 1
            if j - i >= 2:
                groups.append(("choice", activities[i:j]))
                i = j
                continue
        groups.append(("single", [activities[i]]))
        i += 1
    return groups


def activity_issues(a: dict) -> list[str]:
    """Return human-readable problems for one activity (empty list = clean)."""
    issues = []
    if not a["name"]["en"]:
        issues.append("no name")
    # Alternatives (is_default False) legitimately inherit the slot's time.
    if a["time"] is None and a["is_default"] is not False:
        issues.append("no time")
    if a["location"] is None:
        issues.append("no location")
    if not a["description"]["en"] and not a["description"]["th"]:
        issues.append("no description")
    if a["slot"] in FOOD_SLOTS and a["cost"] is None:
        issues.append("no cost")
    if a["slot"] in FOOD_SLOTS and a["links"]["map"] is None:
        issues.append("no map")
    return issues


def esc(value) -> str:
    """HTML-escape; render None as a 'missing' marker; keep line breaks."""
    if value is None or value == "":
        return '<span class="missing">— missing —</span>'
    return html.escape(str(value)).replace("\n", "<br>")


def render_activity(a: dict, issues: list[str]) -> str:
    """Render one activity card as an <article> HTML string."""
    cls = "activity"
    if issues:
        cls += " has-issue"
    if a["is_default"]:
        cls += " is-default"
    p = [f"<article class='{cls}'>", "<div class='act-head'>",
         f"<span class='time'>{html.escape(a['time']) if a['time'] else '—'}</span>"]
    if a["slot"]:
        p.append(f"<span class='slot'>{html.escape(a['slot'])}</span>")
    if a["is_default"]:
        p.append("<span class='default'>★ default</span>")
    p.append(f"<span class='title'>{esc(a['name']['en'])}</span>")
    p.append("</div>")
    if a["name"]["th"]:
        p.append(f"<div class='titleth'>{html.escape(a['name']['th'])}</div>")

    meta = []
    if a["location"]:
        meta.append(f"<span class='lbl'>📍</span> {html.escape(a['location'])}")
    if a["duration_min"] is not None:
        meta.append(f"<span class='lbl'>⏱</span> {a['duration_min']}m")
    if a["cost"]:
        meta.append(f"<span class='lbl'>💴</span> {html.escape(str(a['cost']))}")
    if a["queue_time"]:
        meta.append(f"<span class='lbl'>queue</span> {html.escape(str(a['queue_time']))}")
    if a["booking_policy"]:
        meta.append(f"<span class='lbl'>booking</span> {html.escape(str(a['booking_policy']))}")
    if meta:
        p.append("<div class='meta'>" + " &nbsp;·&nbsp; ".join(meta) + "</div>")

    if a["description"]["en"] or a["description"]["th"]:
        p.append("<div class='desc'>")
        if a["description"]["en"]:
            p.append(esc(a["description"]["en"]))
        if a["description"]["th"]:
            p.append(f"<div class='th'>{esc(a['description']['th'])}</div>")
        p.append("</div>")

    link_html = []
    for label, key in (("Map", "map"), ("Route", "walking_route"), ("IG", "ig"),
                       ("FB", "fb"), ("TikTok", "tt"), ("Web", "website")):
        url = a["links"].get(key)
        if isinstance(url, str) and url.startswith("http"):
            link_html.append(
                f"<a href='{html.escape(url, quote=True)}' target='_blank' rel='noopener'>{label}</a>")
    if link_html:
        p.append("<div class='links'>" + "".join(link_html) + "</div>")

    if issues:
        p.append("<div class='chips'>"
                 + "".join(f"<span class='chip'>{html.escape(i)}</span>" for i in issues)
                 + "</div>")
    p.append("</article>")
    return "".join(p)


HTML_CSS = """
:root { color-scheme: light dark; }
* { box-sizing: border-box; }
body { font-family: system-ui, -apple-system, "Segoe UI", sans-serif; margin: 0;
       background: #f6f7f9; color: #1c2024; line-height: 1.5; }
header { background: #1c2024; color: #fff; padding: 20px 28px; position: sticky; top: 0; z-index: 5; }
header h1 { margin: 0 0 4px; font-size: 20px; }
header .sub { opacity: .8; font-size: 13px; }
.stats { display: flex; flex-wrap: wrap; gap: 16px; margin-top: 12px; font-size: 13px; }
.stats b { font-size: 16px; }
.controls { margin-top: 12px; font-size: 13px; }
main { max-width: 920px; margin: 0 auto; padding: 24px 16px 80px; }
.warn { background: #fff4e5; border: 1px solid #ffce7a; color: #7a4d00; padding: 10px 14px;
        border-radius: 8px; margin: 0 0 16px; font-size: 13px; }
details.overview { background: #fff; border: 1px solid #e3e6ea; border-radius: 10px;
                   padding: 12px 16px; margin-bottom: 20px; }
details.overview summary { cursor: pointer; font-weight: 600; }
.kv { margin: 8px 0; font-size: 14px; }
.kv .k { color: #687076; font-size: 12px; text-transform: uppercase; letter-spacing: .03em; }
.day { margin: 26px 0 8px; }
.day h2 { font-size: 17px; margin: 0 0 2px; }
.day .dayth { color: #687076; font-size: 13px; }
.activity { background: #fff; border: 1px solid #e3e6ea; border-left: 4px solid #c8cdd2;
            border-radius: 10px; padding: 12px 14px; margin: 10px 0; }
.activity.has-issue { border-left-color: #e5484d; }
.act-head { display: flex; align-items: baseline; gap: 10px; flex-wrap: wrap; }
.time { font-variant-numeric: tabular-nums; font-weight: 700; min-width: 48px; }
.slot { background: #eef1f4; border-radius: 999px; padding: 1px 10px; font-size: 12px; }
.default { background: #e7f5e9; color: #1a7f37; border-radius: 999px; padding: 1px 8px; font-size: 11px; }
.title { font-weight: 600; }
.titleth { color: #687076; font-size: 13px; }
.meta { font-size: 13px; color: #41464b; margin-top: 6px; }
.meta .lbl { color: #687076; }
.desc { font-size: 13px; margin-top: 6px; }
.desc .th { color: #687076; }
.links a { font-size: 12px; margin-right: 10px; }
.chips { margin-top: 8px; }
.chip { display: inline-block; background: #fdecec; color: #b42318; border: 1px solid #f4b9b9;
        border-radius: 999px; padding: 1px 9px; font-size: 11px; margin: 2px 4px 0 0; }
.missing { color: #b42318; font-style: italic; font-size: 12px; }
.is-default { border-left-color: #1a7f37; }
.carousel { margin: 12px 0; }
.carousel-bar { display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }
.choice-badge { background: #eaf2ff; color: #1d4ed8; border: 1px solid #c3d9ff;
                border-radius: 999px; padding: 1px 10px; font-size: 12px; font-weight: 600; }
.carousel-hint { color: #9aa1a8; font-size: 11px; user-select: none; }
.carousel-track { display: flex; gap: 10px; overflow-x: auto; scroll-snap-type: x mandatory;
                  padding-bottom: 8px; cursor: grab; scrollbar-width: thin; }
.carousel-track.dragging { cursor: grabbing; scroll-snap-type: none; }
.carousel-track .activity { flex: 0 0 auto; width: 78%; max-width: 460px; margin: 0;
                            scroll-snap-align: start; }
body.issues-only .activity:not(.has-issue) { display: none; }
body.issues-only .day:not(.has-issue-day) { display: none; }
body.issues-only .carousel:not(.has-issue) { display: none; }
"""

HTML_JS = """
const cb = document.getElementById('only');
cb.addEventListener('change', () => document.body.classList.toggle('issues-only', cb.checked));

// Drag-to-scroll for choice carousels (mouse + touch via pointer events).
document.querySelectorAll('.carousel-track').forEach(track => {
  let down = false, startX = 0, startLeft = 0, moved = false;
  track.addEventListener('pointerdown', e => {
    down = true; moved = false; startX = e.pageX; startLeft = track.scrollLeft;
    track.classList.add('dragging'); track.setPointerCapture(e.pointerId);
  });
  track.addEventListener('pointermove', e => {
    if (!down) return;
    const dx = e.pageX - startX;
    if (Math.abs(dx) > 3) moved = true;
    track.scrollLeft = startLeft - dx;
    e.preventDefault();
  });
  const end = () => { down = false; track.classList.remove('dragging'); };
  track.addEventListener('pointerup', end);
  track.addEventListener('pointercancel', end);
  // Suppress accidental link clicks after a drag.
  track.addEventListener('click', e => { if (moved) e.preventDefault(); }, true);
});
"""


def _overview_kv(label: str, value) -> str:
    if value is None:
        return ""
    if isinstance(value, dict) and set(value) == {"primary", "details"}:
        det = value["details"]
        det_s = json.dumps(det, ensure_ascii=False, indent=2) if isinstance(det, (dict, list)) else det
        body = esc(value["primary"]) + (f'<br><small>{esc(det_s)}</small>' if det else "")
    elif isinstance(value, (dict, list)):
        body = f"<pre>{esc(json.dumps(value, ensure_ascii=False, indent=2))}</pre>"
    else:
        body = esc(value)
    return f'<div class="kv"><div class="k">{html.escape(label)}</div>{body}</div>'


def render_html(data: dict) -> str:
    ov = data["overview"]
    title = ov.get("title")
    title_str = title["primary"] if isinstance(title, dict) else (title or "Trip Plan")

    # Aggregate stats.
    all_acts = [a for d in data["days"] for a in d["activities"]]
    issue_map = {id(a): activity_issues(a) for a in all_acts}
    n_acts = len(all_acts)
    n_issue = sum(1 for a in all_acts if issue_map[id(a)])

    # Data-quality banners (heuristics for "wrong information").
    warnings = []
    lg_en = ov.get("logistic_guide_en")
    lg_en_s = lg_en["primary"] if isinstance(lg_en, dict) else lg_en
    if isinstance(lg_en_s, str) and THAI_RE.search(lg_en_s):
        warnings.append("‘Logistic Guide (EN)’ contains Thai text — EN/TH columns look swapped in the source.")

    parts = ["<!doctype html><html lang='en'><head><meta charset='utf-8'>",
             "<meta name='viewport' content='width=device-width, initial-scale=1'>",
             f"<title>{html.escape(title_str)} — Review</title>",
             f"<style>{HTML_CSS}</style></head><body>"]

    parts.append("<header>")
    parts.append(f"<h1>{html.escape(title_str)}</h1>")
    if data.get("reference_date"):
        parts.append(f"<div class='sub'>{html.escape(str(data['reference_date']))}</div>")
    parts.append("<div class='stats'>"
                 f"<span><b>{len(data['days'])}</b> days</span>"
                 f"<span><b>{n_acts}</b> activities</span>"
                 f"<span><b>{n_issue}</b> with issues</span>"
                 f"<span><b>{len(data['highlights'])}</b> highlights</span>"
                 "</div>")
    parts.append("<div class='controls'><label>"
                 "<input type='checkbox' id='only'> Show only activities with issues</label></div>")
    parts.append("</header><main>")

    for w in warnings:
        parts.append(f"<div class='warn'>⚠ {html.escape(w)}</div>")

    # Overview (collapsed by default).
    parts.append("<details class='overview'><summary>Trip overview</summary>")
    for field in OVERVIEW_COLS:
        if field == "title":
            continue
        parts.append(_overview_kv(field.replace("_", " ").title(), ov.get(field)))
    parts.append("</details>")

    # Highlights.
    if data["highlights"]:
        parts.append("<details class='overview' open><summary>Highlights</summary>")
        for h in data["highlights"]:
            lvl = f" {html.escape(str(h['level']))}" if h.get("level") else ""
            parts.append(f"<div class='kv'><b>{esc(h['name'])}</b>{lvl}<br>{esc(h.get('description'))}</div>")
        parts.append("</details>")

    # Itinerary.
    for day in data["days"]:
        day_has_issue = any(issue_map[id(a)] for a in day["activities"])
        cls = "day has-issue-day" if day_has_issue else "day"
        parts.append(f"<section class='{cls}'>")
        nm = day["name"]["en"] or ""
        parts.append(f"<h2>Day {day['day']} — {html.escape(nm)}</h2>")
        if day["name"]["th"]:
            parts.append(f"<div class='dayth'>{html.escape(day['name']['th'])}</div>")

        for kind, members in group_choices(day["activities"]):
            if kind == "choice":
                group_issue = any(issue_map[id(m)] for m in members)
                gc = "carousel has-issue" if group_issue else "carousel"
                parts.append(f"<div class='{gc}'>")
                parts.append(
                    "<div class='carousel-bar'>"
                    f"<span class='choice-badge'>Choose 1 of {len(members)} · "
                    f"{html.escape(members[0]['slot'] or '')}</span>"
                    "<span class='carousel-hint'>↔ drag to compare</span></div>")
                parts.append("<div class='carousel-track'>")
                for m in members:
                    parts.append(render_activity(m, issue_map[id(m)]))
                parts.append("</div></div>")
            else:
                a = members[0]
                parts.append(render_activity(a, issue_map[id(a)]))
        parts.append("</section>")

    parts.append(f"</main><script>{HTML_JS}</script></body></html>")
    return "".join(parts)


# --- Spreadsheet-mimic HTML (exact Excel layout: columns across, rows down) --

# Activity-level columns in Excel order (Day / Name EN / Name TH are handled
# separately as the leading day columns). Header text matches the spreadsheet.
SHEET_ACT_COLS = [
    ("Location", lambda a: a["location"]),
    ("Slot", lambda a: a["slot"]),
    ("Default?", lambda a: a["is_default"]),
    ("Time", lambda a: a["time"]),
    ("Duration (+mins)", lambda a: a["duration_min"]),
    ("Priority", lambda a: a["priority"]),
    ("Activity Name (EN)", lambda a: a["name"]["en"]),
    ("Activity Name (TH)", lambda a: a["name"]["th"]),
    ("Description (EN)", lambda a: a["description"]["en"]),
    ("Description (TH)", lambda a: a["description"]["th"]),
    ("Cost", lambda a: a["cost"]),
    ("Map URL", lambda a: a["links"]["map"]),
    ("Walking Route URL", lambda a: a["links"]["walking_route"]),
    ("Extra Notes (EN)", lambda a: a["notes"]["en"]),
    ("Extra Notes (TH)", lambda a: a["notes"]["th"]),
    ("Important Remark (EN)", lambda a: a["remark"]["en"]),
    ("Important Remark (TH)", lambda a: a["remark"]["th"]),
    ("queueTime", lambda a: a["queue_time"]),
    ("bookingPolicy", lambda a: a["booking_policy"]),
    ("How to Book", lambda a: a["how_to_book"]),
    ("Category", lambda a: a["category"]),
    ("Rating", lambda a: a["rating"]),
    ("Operating Hours", lambda a: a["operating_hours"]),
    ("Google Maps API call", lambda a: a["maps_api_call"]),
    ("IG Link", lambda a: a["links"]["ig"]),
    ("FB Link", lambda a: a["links"]["fb"]),
    ("TT Link", lambda a: a["links"]["tt"]),
    ("Website Link", lambda a: a["links"]["website"]),
]
SHEET_HEADERS = ["Day", "Name (EN)", "Name (TH)"] + [h for h, _ in SHEET_ACT_COLS]

# Headers that hold long text or URLs get a wider default column.
WIDE_HEADERS = {
    "Title", "Description", "Description (EN)", "Description (TH)",
    "Extra Notes (EN)", "Extra Notes (TH)", "Important Remark (EN)",
    "Important Remark (TH)", "Logistic Guide (EN)", "Logistic Guide (TH)",
    "Accommodation Guide (EN)", "Accommodation Guide (TH)", "Food Guide (EN)",
    "Food Guide (TH)", "Remark (EN)", "Remark (TH)", "Queue Guide (EN)",
    "Queue Guide (TH)",
}
URL_HEADERS = {
    "Map URL", "Walking Route URL", "Website Link", "IG Link", "FB Link",
    "TT Link", "Available Airports", "Car Rental", "Recommended Period 1",
    "Available Period", "How to Book",
}
MEDIUM_HEADERS = {
    "Name (EN)", "Name (TH)", "Location", "Activity Name (EN)",
    "Activity Name (TH)", "Cost", "Operating Hours",
}

SHEET_CSS = """
* { box-sizing: border-box; }
body { font-family: system-ui, -apple-system, "Segoe UI", sans-serif; margin: 0;
       background: #f6f7f9; color: #1c2024; }
header { background: #1c2024; color: #fff; padding: 14px 20px; position: sticky; top: 0; z-index: 9; }
header h1 { margin: 0; font-size: 17px; }
header .sub { opacity: .85; font-size: 12px; margin-top: 2px; }
main { padding: 16px; }
h2.block { font-size: 15px; margin: 4px 0 8px; }
.tablewrap { overflow: auto; max-height: 84vh; border: 1px solid #d4d8dd;
             border-radius: 6px; margin-bottom: 28px; background: #fff; cursor: grab; }
.tablewrap.panning { cursor: grabbing; user-select: none; }
table { border-collapse: separate; border-spacing: 0; table-layout: fixed;
        width: max-content; min-width: 100%; font-size: 12px; }
th, td { border-right: 1px solid #e1e5ea; border-bottom: 1px solid #e1e5ea;
         padding: 5px 8px; vertical-align: top; text-align: left;
         white-space: pre-wrap; word-break: break-word; overflow: hidden; }
thead th { position: sticky; top: 0; background: #1c2024; color: #fff;
           z-index: 3; white-space: normal; }
tbody td:first-child, tbody th:first-child { position: sticky; left: 0;
           background: #fff; font-weight: 700; z-index: 1; }
tbody tr:nth-child(even) td { background: #fafbfc; }
tbody tr:nth-child(even) td:first-child { background: #f3f5f7; }
tr.dayrow td { background: #e7edf5; color: #1d3a66; font-weight: 700;
               position: sticky; left: 0; z-index: 2; white-space: nowrap; }
td.num { text-align: right; font-variant-numeric: tabular-nums; }
td.flag { text-align: center; font-weight: 700; }
a { color: #1d4ed8; }
.col-resizer { position: absolute; top: 0; right: 0; width: 7px; height: 100%;
               cursor: col-resize; user-select: none; touch-action: none; }
.col-resizer:hover, .col-resizer.resizing { background: rgba(255,255,255,.4); }
"""

SHEET_JS = """
// Drag the right edge of any header cell to resize that column.
document.querySelectorAll('table.sheet').forEach(table => {
  const cols = table.querySelectorAll('colgroup col');
  table.querySelectorAll('thead th').forEach((th, i) => {
    const r = document.createElement('div');
    r.className = 'col-resizer';
    th.appendChild(r);
    let startX = 0, startW = 0;
    r.addEventListener('pointerdown', e => {
      startX = e.pageX;
      startW = th.getBoundingClientRect().width;
      r.setPointerCapture(e.pointerId);
      r.classList.add('resizing');
      e.preventDefault(); e.stopPropagation();
    });
    r.addEventListener('pointermove', e => {
      if (!r.hasPointerCapture(e.pointerId)) return;
      cols[i].style.width = Math.max(44, startW + (e.pageX - startX)) + 'px';
    });
    const end = e => { r.classList.remove('resizing');
      try { r.releasePointerCapture(e.pointerId); } catch (_) {} };
    r.addEventListener('pointerup', end);
    r.addEventListener('pointercancel', end);
  });
});

// Grab-and-drag to pan each table left/right (and up/down).
document.querySelectorAll('.tablewrap').forEach(wrap => {
  let down = false, startX = 0, startY = 0, sl = 0, st = 0, moved = false;
  wrap.addEventListener('pointerdown', e => {
    if (e.target.closest('.col-resizer') || e.target.closest('a')) return;
    down = true; moved = false;
    startX = e.pageX; startY = e.pageY; sl = wrap.scrollLeft; st = wrap.scrollTop;
    wrap.classList.add('panning'); wrap.setPointerCapture(e.pointerId);
  });
  wrap.addEventListener('pointermove', e => {
    if (!down) return;
    const dx = e.pageX - startX, dy = e.pageY - startY;
    if (Math.abs(dx) > 3 || Math.abs(dy) > 3) moved = true;
    wrap.scrollLeft = sl - dx;
    wrap.scrollTop = st - dy;
    e.preventDefault();
  });
  const end = e => { down = false; wrap.classList.remove('panning');
    try { wrap.releasePointerCapture(e.pointerId); } catch (_) {} };
  wrap.addEventListener('pointerup', end);
  wrap.addEventListener('pointercancel', end);
  // Don't fire link clicks that were actually drags.
  wrap.addEventListener('click', e => { if (moved) { e.preventDefault(); e.stopPropagation(); } }, true);
});
"""


def _col_width(header) -> int:
    if header in WIDE_HEADERS:
        return 340
    if header in URL_HEADERS:
        return 230
    if header in MEDIUM_HEADERS:
        return 180
    if header == "Day":
        return 56
    return 130


def _colgroup(headers, first_width: int | None = None) -> str:
    cols = []
    for i, h in enumerate(headers):
        w = first_width if (i == 0 and first_width) else _col_width(h)
        cols.append(f"<col style='width:{w}px'>")
    return "<colgroup>" + "".join(cols) + "</colgroup>"


def _sheet_cell(value) -> str:
    if value is None:
        return ""
    if value is True:
        return "Y"
    if value is False:
        return "N"
    text = str(value)
    if text.startswith("http"):
        return (f"<a href='{html.escape(text, quote=True)}' target='_blank' "
                f"rel='noopener'>{html.escape(text)}</a>")
    return html.escape(text)


def render_overview_table(ws: Worksheet) -> str:
    """Reproduce the overview block (rows 1-13, cols A-V) exactly from the sheet."""
    last_col = OVERVIEW_COLS["queue_guide_th"]  # V (22)
    headers = [cell(ws, 1, c) for c in range(1, last_col + 1)]
    parts = ["<h2 class='block'>Overview</h2><div class='tablewrap'><table class='sheet'>"]
    parts.append(_colgroup(headers, first_width=150))
    parts.append("<thead><tr>")
    for h in headers:
        parts.append(f"<th>{html.escape(str(h)) if h is not None else ''}</th>")
    parts.append("</tr></thead><tbody>")
    for r in range(ROW_PRIMARY, ROW_REFERENCE_DATE + 1):  # rows 2..13
        parts.append("<tr>")
        for c in range(1, last_col + 1):
            tag = "th" if c == 1 else "td"
            parts.append(f"<{tag}>{_sheet_cell(cell(ws, r, c))}</{tag}>")
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def _ov_split(v):
    """Distinguish an extract_overview {primary, details} wrapper from a plain
    value (which may itself be a parsed-JSON dict/list). Returns (primary, details)."""
    if isinstance(v, dict) and "primary" in v and set(v) <= {"primary", "details"}:
        return v.get("primary"), v.get("details")
    return v, None


def _ov_disp(v):
    """Render a parsed-JSON value back to a compact string for the sheet view."""
    if isinstance(v, (dict, list)):
        return json.dumps(v, ensure_ascii=False)
    return v


def render_overview_table_from_data(data: dict) -> str:
    """Rebuild the overview block from the extracted JSON alone (no worksheet).

    The worksheet-based render_overview_table() reproduces the raw grid exactly;
    this variant lets render_sheet_html() run from JSON (used by render_plan.py /
    the visualize-plan skill). Columns follow the canonical B..V layout, with col
    A carrying the row label (Primary / Details / Highlight N / Reference Date)."""
    fields = list(OVERVIEW_COLS.keys())  # B..V, in column order
    ov = data.get("overview", {}) or {}
    headers = [""] + [OVERVIEW_LABELS.get(f, f) for f in fields]
    parts = ["<h2 class='block'>Overview</h2><div class='tablewrap'><table class='sheet'>"]
    parts.append(_colgroup(headers, first_width=150))
    parts.append("<thead><tr>")
    for h in headers:
        parts.append(f"<th>{html.escape(h)}</th>")
    parts.append("</tr></thead><tbody>")

    split = {f: _ov_split(ov.get(f)) for f in fields}
    # Primary + Details value rows.
    for label, idx in (("Primary", 0), ("Details", 1)):
        parts.append(f"<tr><th>{label}</th>")
        for f in fields:
            parts.append(f"<td>{_sheet_cell(_ov_disp(split[f][idx]))}</td>")
        parts.append("</tr>")
    # Highlight rows: name->title col, description->description col, level->levels col.
    for i, h in enumerate(data.get("highlights", []) or [], start=1):
        by_col = {
            OVERVIEW_COLS["title"]: h.get("name"),
            OVERVIEW_COLS["description"]: h.get("description"),
            OVERVIEW_COLS["levels"]: h.get("level"),
        }
        parts.append(f"<tr><th>Highlight {i}</th>")
        for f in fields:
            parts.append(f"<td>{_sheet_cell(by_col.get(OVERVIEW_COLS[f]))}</td>")
        parts.append("</tr>")
    # Reference date row.
    if data.get("reference_date") is not None:
        parts.append("<tr><th>Reference Date</th>")
        parts.append(f"<td>{_sheet_cell(_ov_disp(data.get('reference_date')))}</td>")
        parts.append("<td></td>" * (len(fields) - 1))
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def render_itinerary_table(data: dict) -> str:
    ncols = len(SHEET_HEADERS)
    parts = ["<h2 class='block'>Itinerary</h2><div class='tablewrap'><table class='sheet'>"]
    parts.append(_colgroup(SHEET_HEADERS))
    parts.append("<thead><tr>")
    parts.append("".join(f"<th>{html.escape(h)}</th>" for h in SHEET_HEADERS))
    parts.append("</tr></thead><tbody>")
    for day in data["days"]:
        nm = day["name"]["en"] or ""
        nm_th = f" / {day['name']['th']}" if day["name"]["th"] else ""
        parts.append(f"<tr class='dayrow'><td colspan='{ncols}'>"
                     f"Day {day['day']} — {html.escape(nm)}{html.escape(nm_th)}</td></tr>")
        for idx, a in enumerate(day["activities"]):
            first = idx == 0
            parts.append("<tr>")
            parts.append(f"<td class='num'>{day['day'] if first else ''}</td>")
            parts.append(f"<td>{html.escape(day['name']['en']) if first and day['name']['en'] else ''}</td>")
            parts.append(f"<td>{html.escape(day['name']['th']) if first and day['name']['th'] else ''}</td>")
            for header, getter in SHEET_ACT_COLS:
                td_cls = ""
                if header in ("Default?", "Google Maps API call"):
                    td_cls = " class='flag'"
                elif header in ("Duration (+mins)", "Rating"):
                    td_cls = " class='num'"
                parts.append(f"<td{td_cls}>{_sheet_cell(getter(a))}</td>")
            parts.append("</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def render_sheet_html(data: dict, ws: Worksheet | None = None) -> str:
    """Spreadsheet-mimic view. With a worksheet, the overview block is reproduced
    exactly (extract path); without one, it is rebuilt from the JSON (render path)."""
    ov = data["overview"]
    title = ov.get("title")
    title_str = title["primary"] if isinstance(title, dict) else (title or "Trip Plan")
    n_acts = sum(len(d["activities"]) for d in data["days"])
    overview_html = (render_overview_table(ws) if ws is not None
                     else render_overview_table_from_data(data))

    return ("<!doctype html><html lang='en'><head><meta charset='utf-8'>"
            "<meta name='viewport' content='width=device-width, initial-scale=1'>"
            f"<title>{html.escape(title_str)} — Sheet</title>"
            f"<style>{SHEET_CSS}</style></head><body>"
            "<header>"
            f"<h1>{html.escape(title_str)}</h1>"
            f"<div class='sub'>Spreadsheet view · {len(data['days'])} days · "
            f"{n_acts} activities · drag a column's right edge to resize</div></header>"
            "<main>"
            + overview_html
            + render_itinerary_table(data)
            + f"</main><script>{SHEET_JS}</script></body></html>")


DEFAULT_INPUT_DIR = Path("templates/input")
DEFAULT_OUTPUT_DIR = Path("templates/output")


def discover_inputs(arg: Path | None) -> list[Path]:
    """Resolve the input(s): a file, a directory of .xlsx, or auto-scan the
    default input dir (templates/input).

    Filenames are arbitrary; only the .xlsx extension matters. Excel lock files
    (~$*.xlsx) are skipped.
    """
    if arg is None:
        search_dir = DEFAULT_INPUT_DIR
    elif arg.is_dir():
        search_dir = arg
    else:
        return [arg]

    files = sorted(
        f for f in search_dir.glob("*.xlsx") if not f.name.startswith("~$")
    )
    if not files:
        raise SystemExit(f"No .xlsx files found in {search_dir}/")
    return files


def process(xlsx: Path, sheet: str | None, out_dir: Path | None) -> None:
    ws = load_worksheet(xlsx, sheet)
    data = extract(ws, xlsx.name)
    stem = xlsx.stem
    # Each plan gets its own folder: templates/output/<stem>/.
    out_dir = (out_dir or DEFAULT_OUTPUT_DIR) / stem
    out_dir.mkdir(parents=True, exist_ok=True)

    # Outputs: JSON (data / LLM-ready) + the two HTML review pages. Markdown is
    # not emitted here — it is a pure function of the JSON, available on demand
    # via `render_plan.py --format md`.
    json_path = out_dir / f"{stem}.json"
    html_path = out_dir / f"{stem}.html"
    sheet_path = out_dir / f"{stem}.sheet.html"
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    html_path.write_text(render_html(data), encoding="utf-8")
    sheet_path.write_text(render_sheet_html(data, ws), encoding="utf-8")

    n_acts = sum(len(d["activities"]) for d in data["days"])
    n_issue = sum(1 for d in data["days"] for a in d["activities"] if activity_issues(a))
    print(f"OK [{xlsx.name} · sheet '{data['sheet']}']: {len(data['days'])} days, "
          f"{n_acts} activities ({n_issue} with issues), {len(data['highlights'])} highlights")
    for p in (json_path, html_path, sheet_path):
        print(f"  -> {p}")


def main():
    ap = argparse.ArgumentParser(description="Extract a Dopamichi trip plan from Excel.")
    ap.add_argument("xlsx", type=Path, nargs="?", default=None,
                    help="Path to a .xlsx file or a folder (default: scan templates/input)")
    ap.add_argument("--sheet", default=None,
                    help="Sheet name (default: first sheet in each workbook)")
    ap.add_argument("--out-dir", type=Path, default=None,
                    help="Output dir (default: templates/output)")
    args = ap.parse_args()

    for xlsx in discover_inputs(args.xlsx):
        process(xlsx, args.sheet, args.out_dir)


if __name__ == "__main__":
    main()
