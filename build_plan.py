"""
Build a Dopamichi trip-plan .xlsx from the extractor's JSON schema.

This is the inverse of ``extract_plan.py``: it takes a plan in the LLM-ready
JSON shape (the same object ``extract_plan.py`` emits — `overview`,
`highlights`, `reference_date`, `days[]`) and writes an Excel workbook whose
cell layout ``extract_plan.py`` can read straight back. That closes the loop:

    /create-plan  →  build_plan.py  →  templates/input/<name>.xlsx
                                            ↓  extract_plan.py
                                       templates/output/<name>.{json,md,html,…}

Layout reproduced (1-based, matching extract_plan.py's column maps):
- Row 1   : overview headers in cols B–V; col A blank.
- Row 2   : overview "Primary" values (col A label = "Primary").
- Row 3   : overview "Details" values (col A label = "Details").
- Rows 4–11: Highlight Place 1–8 — name col B, description col C, level col F.
- Row 13  : Reference Date — label col A, value col B.
- Row 14  : itinerary header (cols A–AE).
- Rows 15+: one activity per row; day number + day name only on a day's
            first row; booleans written as Y/N; blanks left empty.

Usage:
    python build_plan.py plan.json
    python build_plan.py plan.json --out templates/input/Tokyo.xlsx --sheet "Trip Rec"
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from openpyxl import Workbook

# Reuse the canonical column maps and row constants so the writer can never
# drift from the reader.
from extract_plan import (
    ITINERARY_COLS,
    JSON_FIELDS,
    OVERVIEW_COLS,
    ROW_DETAILS,
    ROW_HIGHLIGHT_FIRST,
    ROW_HIGHLIGHT_LAST,
    ROW_ITINERARY_FIRST,
    ROW_ITINERARY_HEADER,
    ROW_PRIMARY,
    ROW_REFERENCE_DATE,
    DEFAULT_INPUT_DIR,
)

# Header text for row 1 (overview) and row 14 (itinerary), keyed by the same
# field names as the column maps. Matches columns.md / the spreadsheet view.
OVERVIEW_HEADERS = {
    "title": "Title",
    "description": "Description",
    "available_period": "Available Period",
    "recommended_period": "Recommended Period 1",
    "levels": "Levels",
    "area_code": "Area code",
    "cover_images": "Cover Images",
    "available_airports": "Available Airports",
    "car_rental": "Car Rental",
    "arrival_to_first_act_hrs": "Arrival to First Act (hrs)",
    "arrival_to_departure_airport_hrs": "Arrival to Departure Airport (hrs)",
    "logistic_guide_en": "Logistic Guide (EN)",
    "logistic_guide_th": "Logistic Guide (TH)",
    "accommodation_guide_en": "Accommodation Guide (EN)",
    "accommodation_guide_th": "Accommodation Guide (TH)",
    "food_guide_en": "Food Guide (EN)",
    "food_guide_th": "Food Guide (TH)",
    "remark_en": "Remark (EN)",
    "remark_th": "Remark (TH)",
    "queue_guide_en": "Queue Guide (EN)",
    "queue_guide_th": "Queue Guide (TH)",
}

ITINERARY_HEADERS = {
    "day": "Day",
    "name_en": "Name (EN)",
    "name_th": "Name (TH)",
    "location": "Location",
    "slot": "Slot",
    "is_default": "Default?",
    "time": "Time",
    "duration_min": "Duration (+mins)",
    "priority": "Priority",
    "activity_en": "Activity Name (EN) (Maps API)",
    "activity_th": "Activity Name (TH) (Maps API)",
    "description_en": "Description (EN)",
    "description_th": "Description (TH)",
    "cost": "Cost (Maps API)",
    "map_url": "Map URL (Maps API)",
    "walking_route_url": "Walking Route URL (Our Route)",
    "extra_notes_en": "Extra Notes (EN)",
    "extra_notes_th": "Extra Notes (TH)",
    "important_remark_en": "Important Remark (EN)",
    "important_remark_th": "Important Remark (TH)",
    "queue_time": "queueTime",
    "booking_policy": "bookingPolicy",
    "how_to_book": "How to Book",
    "category": "Category (pick in app)",
    "rating": "Rating (Maps API)",
    "operating_hours": "Operating Hours (Maps API)",
    "maps_api_call": "Google Maps API call",
    "ig_link": "IG Link",
    "fb_link": "FB Link",
    "tt_link": "TT Link",
    "website_link": "Website Link",
}


def bool_to_yn(value):
    """True/False -> 'Y'/'N'; None (or anything else) -> None (empty cell)."""
    if value is True:
        return "Y"
    if value is False:
        return "N"
    return None


def _scalarize(value):
    """Render a value for a cell: dict/list -> JSON string; else as-is."""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def write_overview(ws, overview: dict) -> None:
    """Write the overview block: headers (row 1), Primary (row 2), Details (row 3).

    An overview field may be a scalar (-> Primary only) or a
    ``{"primary": ..., "details": ...}`` pair (-> both rows). JSON_FIELDS that
    still hold a dict/list are serialized back to a JSON string.
    """
    ws.cell(row=ROW_PRIMARY, column=1, value="Primary")
    ws.cell(row=ROW_DETAILS, column=1, value="Details")

    for field, col in OVERVIEW_COLS.items():
        ws.cell(row=1, column=col, value=OVERVIEW_HEADERS.get(field, field))
        value = overview.get(field)
        if value is None:
            continue
        if isinstance(value, dict) and set(value) == {"primary", "details"}:
            primary, details = value["primary"], value["details"]
        else:
            primary, details = value, None
        if field in JSON_FIELDS:
            primary, details = _scalarize(primary), _scalarize(details)
        if primary is not None:
            ws.cell(row=ROW_PRIMARY, column=col, value=primary)
        if details is not None:
            ws.cell(row=ROW_DETAILS, column=col, value=details)


def write_highlights(ws, highlights: list[dict]) -> None:
    """Write up to 8 highlights into rows 4–11 (name col B, desc col C, level col F)."""
    name_col = OVERVIEW_COLS["title"]        # B
    desc_col = OVERVIEW_COLS["description"]  # C
    level_col = OVERVIEW_COLS["levels"]      # F
    for i, row in enumerate(range(ROW_HIGHLIGHT_FIRST, ROW_HIGHLIGHT_LAST + 1)):
        ws.cell(row=row, column=1, value=f"Highlight Place {i + 1}")
        if i >= len(highlights):
            continue
        h = highlights[i]
        if h.get("name") is not None:
            ws.cell(row=row, column=name_col, value=h["name"])
        if h.get("description") is not None:
            ws.cell(row=row, column=desc_col, value=h["description"])
        if h.get("level") is not None:
            ws.cell(row=row, column=level_col, value=h["level"])


def write_reference_date(ws, reference_date) -> None:
    ws.cell(row=ROW_REFERENCE_DATE, column=1, value="Reference Date")
    if reference_date is not None:
        ws.cell(row=ROW_REFERENCE_DATE, column=2, value=_scalarize(reference_date))


def write_itinerary(ws, days: list[dict]) -> None:
    """Write the itinerary header (row 14) and one row per activity (rows 15+)."""
    C = ITINERARY_COLS
    for field, col in C.items():
        ws.cell(row=ROW_ITINERARY_HEADER, column=col,
                value=ITINERARY_HEADERS.get(field, field))

    row = ROW_ITINERARY_FIRST
    for day in days:
        activities = day.get("activities") or []
        name = day.get("name") or {}
        for idx, a in enumerate(activities):
            first = idx == 0
            if first:
                if day.get("day") is not None:
                    ws.cell(row=row, column=C["day"], value=day["day"])
                if name.get("en") is not None:
                    ws.cell(row=row, column=C["name_en"], value=name["en"])
                if name.get("th") is not None:
                    ws.cell(row=row, column=C["name_th"], value=name["th"])
            _write_activity(ws, row, a)
            row += 1


def _put(ws, row: int, col: int, value) -> None:
    """Set a cell only when the value is meaningful (keeps blanks truly empty)."""
    if value is not None:
        ws.cell(row=row, column=col, value=value)


def _write_activity(ws, row: int, a: dict) -> None:
    C = ITINERARY_COLS
    name = a.get("name") or {}
    desc = a.get("description") or {}
    notes = a.get("notes") or {}
    remark = a.get("remark") or {}
    links = a.get("links") or {}

    _put(ws, row, C["location"], a.get("location"))
    _put(ws, row, C["slot"], a.get("slot"))
    _put(ws, row, C["is_default"], bool_to_yn(a.get("is_default")))
    _put(ws, row, C["time"], a.get("time"))
    _put(ws, row, C["duration_min"], a.get("duration_min"))
    _put(ws, row, C["priority"], a.get("priority"))
    _put(ws, row, C["activity_en"], name.get("en"))
    _put(ws, row, C["activity_th"], name.get("th"))
    _put(ws, row, C["description_en"], desc.get("en"))
    _put(ws, row, C["description_th"], desc.get("th"))
    _put(ws, row, C["cost"], a.get("cost"))
    _put(ws, row, C["map_url"], links.get("map"))
    _put(ws, row, C["walking_route_url"], links.get("walking_route"))
    _put(ws, row, C["extra_notes_en"], notes.get("en"))
    _put(ws, row, C["extra_notes_th"], notes.get("th"))
    _put(ws, row, C["important_remark_en"], remark.get("en"))
    _put(ws, row, C["important_remark_th"], remark.get("th"))
    _put(ws, row, C["queue_time"], a.get("queue_time"))
    _put(ws, row, C["booking_policy"], a.get("booking_policy"))
    _put(ws, row, C["how_to_book"], a.get("how_to_book"))
    _put(ws, row, C["category"], a.get("category"))
    _put(ws, row, C["rating"], a.get("rating"))
    _put(ws, row, C["operating_hours"], a.get("operating_hours"))
    _put(ws, row, C["maps_api_call"], bool_to_yn(a.get("maps_api_call")))
    _put(ws, row, C["ig_link"], links.get("ig"))
    _put(ws, row, C["fb_link"], links.get("fb"))
    _put(ws, row, C["tt_link"], links.get("tt"))
    _put(ws, row, C["website_link"], links.get("website"))


def build(data: dict, sheet_name: str | None = None) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or data.get("sheet") or "Trip Plan")[:31]
    write_overview(ws, data.get("overview") or {})
    write_highlights(ws, data.get("highlights") or [])
    write_reference_date(ws, data.get("reference_date"))
    write_itinerary(ws, data.get("days") or [])
    return wb


def _default_out(data: dict, json_path: Path) -> Path:
    """Pick an output path: <input-dir>/<source_file or title or json-stem>.xlsx."""
    src = data.get("source_file")
    if src:
        stem = Path(src).stem
    else:
        title = (data.get("overview") or {}).get("title")
        if isinstance(title, dict):
            title = title.get("primary")
        stem = str(title) if title else json_path.stem
    return DEFAULT_INPUT_DIR / f"{stem}.xlsx"


def main():
    ap = argparse.ArgumentParser(
        description="Build a Dopamichi trip-plan .xlsx from the extractor's JSON.")
    ap.add_argument("json", type=Path, help="Plan JSON (extractor schema)")
    ap.add_argument("--out", type=Path, default=None,
                    help="Output .xlsx (default: templates/input/<name>.xlsx)")
    ap.add_argument("--sheet", default=None, help="Worksheet name (default: 'Trip Plan')")
    args = ap.parse_args()

    data = json.loads(args.json.read_text(encoding="utf-8"))
    out = args.out or _default_out(data, args.json)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = build(data, args.sheet)
    wb.save(out)

    n_days = len(data.get("days") or [])
    n_acts = sum(len(d.get("activities") or []) for d in (data.get("days") or []))
    print(f"OK: wrote {out}  ({n_days} days, {n_acts} activities)")


if __name__ == "__main__":
    main()
