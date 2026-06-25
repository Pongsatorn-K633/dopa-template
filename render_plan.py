"""Render a Dopamichi plan JSON into human/visual artifacts — without Excel.

Where ``extract_plan.py`` is the Excel reader and ``build_plan.py`` the Excel
writer, this script is the **renderer**: it turns an already-extracted plan JSON
(the LLM-ready, fixed-schema form) into the readable Markdown and the two QC HTML
pages, reusing ``extract_plan.py``'s renderers so the formats never drift.

It backs two skills that operate on JSON rather than Excel:

    /create-plan     ->  render_plan.py <plan>.json --format md     (plan.md)
    /visualize-plan  ->  render_plan.py <plan>.json --format html   (.html + .sheet.html)

Outputs are written next to the input JSON (same folder, same stem). The
argument may be the ``.json`` itself or its sibling ``.md`` — a ``.md`` path is
resolved to the ``<stem>.json`` in the same folder.

    PYTHONIOENCODING=utf-8 PYTHONUTF8=1 ./.venv/Scripts/python.exe \
        render_plan.py "templates/output/Dopamichi/Dopamichi.json" --format both
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from extract_plan import render_html, render_sheet_html, to_markdown


def resolve_json(arg: Path) -> Path:
    """Accept the plan .json or its sibling .md; return the .json to render from.

    The file must be a .json or .md (the renderer needs the structured plan);
    anything else is rejected so an .xlsx isn't passed here by mistake."""
    suffix = arg.suffix.lower()
    if suffix == ".json":
        json_path = arg
    elif suffix == ".md":
        json_path = arg.with_suffix(".json")
    else:
        raise SystemExit(
            f"Expected a .json or .md file, got '{arg.name}'. "
            "render_plan.py renders from the plan JSON (point it at <stem>.json)."
        )
    if not json_path.exists():
        raise SystemExit(f"Plan JSON not found: {json_path}")
    return json_path


def process(json_path: Path, fmt: str, out_dir: Path | None,
            stem: str | None = None) -> None:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    out_dir = out_dir or json_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    # Output files are named after the destination folder when a stem override is
    # given (e.g. /visualize-plan → visualize/<folder>/<folder>.html); otherwise
    # they follow the input JSON's stem.
    stem = stem or json_path.stem

    written: list[Path] = []
    if fmt in ("md", "both"):
        md_path = out_dir / f"{stem}.md"
        md_path.write_text(to_markdown(data), encoding="utf-8")
        written.append(md_path)
    if fmt in ("html", "both"):
        html_path = out_dir / f"{stem}.html"
        sheet_path = out_dir / f"{stem}.sheet.html"
        html_path.write_text(render_html(data), encoding="utf-8")
        # No worksheet here: render_sheet_html rebuilds the overview from JSON.
        sheet_path.write_text(render_sheet_html(data), encoding="utf-8")
        written.extend([html_path, sheet_path])

    n_days = len(data.get("days", []))
    n_acts = sum(len(d.get("activities", [])) for d in data.get("days", []))
    print(f"OK [{json_path.name}]: {n_days} days, {n_acts} activities -> {fmt}")
    for p in written:
        print(f"  -> {p}")


def main():
    ap = argparse.ArgumentParser(
        description="Render a Dopamichi plan JSON into Markdown and/or QC HTML."
    )
    ap.add_argument("plan", type=Path, help="Plan .json (or its sibling .md)")
    ap.add_argument("--format", choices=("md", "html", "both"), default="both",
                    help="What to render (default: both)")
    ap.add_argument("--out-dir", type=Path, default=None,
                    help="Output dir (default: alongside the input JSON)")
    ap.add_argument("--visualize", action="store_true",
                    help="Write into visualize/<source-folder>/ at the repo root "
                         "(mirrors the JSON's parent folder name, so extracted and "
                         "edited plans never collide). Used by /visualize-plan. "
                         "An explicit --out-dir overrides this.")
    args = ap.parse_args()

    json_path = resolve_json(args.plan)
    out_dir = args.out_dir
    stem = None
    if out_dir is None and args.visualize:
        repo_root = Path(__file__).resolve().parent
        folder = json_path.parent.name
        out_dir = repo_root / "visualize" / folder
        stem = folder  # name output files after the folder
    process(json_path, args.format, out_dir, stem)


if __name__ == "__main__":
    main()
