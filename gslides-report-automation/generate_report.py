#!/usr/bin/env python3
"""
Half-automation generator for Cogwheel Marketing Google Slides SEO & AI Visibility reports.

Usage:
  python3 generate_report.py --data client_data.json --dry-run
  python3 generate_report.py --data client_data.json
  python3 generate_report.py --template-url "https://docs.google.com/presentation/d/.../edit" --data client_data.json
"""

import argparse
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Dict, List, Tuple


DUMMY_PATTERNS = {
    "badge_top": "EXAMPLE · DUMMY DATA · OLD BASELINE",
    "dummy_chip": "EXAMPLE · DUMMY DATA",
    "dummy_footer": " · DUMMY DATA",
    "brand_line": "BRAND.COM · SHERATON (MARRIOTT)",
    "hotel_name": "SHERATON FORT WORTH DOWNTOWN HOTEL",
    "hotel_short": "Sheraton Fort Worth Downtown",
    "domain_line": "marriott.com · Sheraton Fort Worth Downtown Hotel pages",
    "program_period": "October 15, 2025 – October 15, 2026",
    "baseline_date": "October 15, 2025",
    "final_date": "October 15, 2026",
    "ai_baseline_week": "Oct 13, 2025",
    "ai_final_week": "Oct 12, 2026",
    "comp_set_short": "Omni, Worthington, Hilton",
    "headline": (
        "Sheraton Fort Worth Downtown after 12 months: est. organic traffic up 21% "
        "and AI visibility up 16 pts since project start"
    ),
    "biggest_gains": "Referring domains 186 → 241 (+30%) · Tracked keywords in top 10: 3 → 6",
    "still_below_target": "Gemini visibility 29% vs 30% target · Backlinks 4.8K → 4.4K (−8%)",
    "largest_change_note": (
        "The largest change was in Mar 2026, when the updated meetings & events page went live."
    ),
    "analysis_placeholder": (
        "[insert of VERY short analysis of what the gains (or losses) means to the hotel "
        "for visibility and what needs to be done to keep them.]"
    ),
    "changes_since_baseline": (
        "Final only: link quality, AI by topic. Buckets, top 10: monthly report #1. "
        "AI by platform: week 2. Traffic: SEMrush history. Spam excluded."
    ),
}


def extract_presentation_id(url_or_id: str) -> str:
    """Extract Google Slides presentation ID from a full URL or return the raw ID."""
    match = re.search(r"/presentation/d/([a-zA-Z0-9_-]+)", url_or_id)
    if match:
        return match.group(1)
    return url_or_id.strip()


def fmt_k(value: float) -> str:
    if abs(value) >= 1000:
        return f"{value / 1000:.1f}K"
    return f"{int(round(value)):,}"


def fmt_currency_k(value: float) -> str:
    if abs(value) >= 1000:
        return f"${value / 1000:.1f}K"
    return f"${int(round(value)):,}"


def delta_symbol(pct: float, threshold: float = 5.0) -> str:
    if abs(pct) <= threshold:
        return "●"
    return "▲" if pct > 0 else "▼"


def build_replacements(data: dict) -> List[Tuple[str, str]]:
    """Build ordered (find, replace) pairs from client JSON data."""
    pairs: Dict[str, str] = {}

    meta = data.get("meta", {})
    kpi = data.get("kpi_glance", {})
    trend = data.get("organic_trend", {})
    work = data.get("work_completed", {})
    a2 = data.get("appendix_a2", {})

    # 1. Remove dummy labels
    if meta.get("badge_top"):
        pairs[DUMMY_PATTERNS["badge_top"]] = meta["badge_top"]
    pairs[DUMMY_PATTERNS["dummy_chip"]] = meta.get("report_badge", "FINAL REPORT")
    pairs[DUMMY_PATTERNS["dummy_footer"]] = ""

    # 2. Meta & Cover
    for key in (
        "brand_line",
        "hotel_name",
        "hotel_short",
        "domain_line",
        "program_period",
        "baseline_date",
        "final_date",
        "ai_baseline_week",
        "ai_final_week",
        "comp_set_short",
    ):
        if meta.get(key):
            pairs[DUMMY_PATTERNS[key]] = str(meta[key])

    # 3. KPI At-a-Glance headline & summaries
    for key in ("headline", "biggest_gains", "still_below_target"):
        if kpi.get(key):
            pairs[DUMMY_PATTERNS[key]] = str(kpi[key])

    # 4. Trend notes & placeholder analysis
    if trend.get("largest_change_note"):
        pairs[DUMMY_PATTERNS["largest_change_note"]] = str(trend["largest_change_note"])
    if trend.get("desktop_analysis"):
        pairs[DUMMY_PATTERNS["analysis_placeholder"]] = str(trend["desktop_analysis"])

    # 5. Work completed total auto-calculation
    if work:
        total_work = sum(int(v) for v in work.values() if isinstance(v, (int, float)))
        pairs["199 optimizations delivered over 12 months"] = (
            f"{total_work} optimizations delivered over 12 months"
        )
        pairs["All work, total\t199"] = f"All work, total\t{total_work}"

    # 6. Appendix A2
    if a2.get("changes_since_baseline"):
        pairs[DUMMY_PATTERNS["changes_since_baseline"]] = str(a2["changes_since_baseline"])

    # 7. Auto-computed KPI delta summaries (only when values differ from dummy)
    rev_b = kpi.get("organic_revenue_baseline")
    rev_f = kpi.get("organic_revenue_final")
    if rev_b and rev_f is not None:
        rev_diff = rev_f - rev_b
        rev_pct = (rev_diff / rev_b) * 100
        sym = delta_symbol(rev_pct)
        sign = "+" if rev_diff >= 0 else "−"
        pairs["$39.6K"] = fmt_currency_k(rev_f)
        pairs["Baseline $38.1K"] = f"Baseline {fmt_currency_k(rev_b)}"
        pairs["● +$1.5K (+4%)"] = f"{sym} {sign}{fmt_currency_k(abs(rev_diff))} ({sign}{abs(rev_pct):.0f}%)"

    # 8. Custom exact overrides supplied by user
    for find_text, replace_text in data.get("exact_replacements", {}).items():
        pairs[str(find_text)] = str(replace_text)

    # Sort longest-first so shorter strings do not clobber longer phrases
    return sorted(pairs.items(), key=lambda item: len(item[0]), reverse=True)


def run_cmd(cmd: List[str]) -> str:
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode != 0:
        raise RuntimeError(
            f"Command failed ({result.returncode}): {' '.join(cmd)}\n"
            f"STDOUT: {result.stdout}\nSTDERR: {result.stderr}"
        )
    return result.stdout.strip()


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Generate a polished Google Slides SEO & AI Visibility report from a template."
    )
    parser.add_argument("--template-url", help="Template Google Slides URL or ID (overrides JSON).")
    parser.add_argument("--data", required=True, help="Path to client JSON data file.")
    parser.add_argument("--dry-run", action="store_true", help="Print planned batch ops without calling gslides.")
    parser.add_argument("--keep-rules", action="store_true", help="Keep the ob_rules instruction slide.")
    parser.add_argument("--save-batch", help="Optional path to save the generated batch JSON.")
    args = parser.parse_args()

    data_path = Path(args.data)
    if not data_path.exists():
        print(f"Error: data file not found: {data_path}", file=sys.stderr)
        return 1

    with data_path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    template_source = args.template_url or data.get("template_url")
    if not template_source:
        print("Error: provide --template-url or set template_url in your JSON file.", file=sys.stderr)
        return 1

    template_id = extract_presentation_id(template_source)
    report_title = data.get("report_title", "Final SEO & AI Visibility Report")
    replacements = build_replacements(data)

    batch_ops = [
        {"op": "replace-all-text", "contains": find_text, "replace_text": replace_text}
        for find_text, replace_text in replacements
        if find_text != replace_text
    ]

    if args.save_batch:
        Path(args.save_batch).write_text(json.dumps(batch_ops, indent=2), encoding="utf-8")
        print(f"Saved batch JSON to {args.save_batch}")

    if args.dry_run:
        print(f"[DRY RUN] Template ID: {template_id}")
        print(f"[DRY RUN] Report title: {report_title}")
        print(f"[DRY RUN] Delete ob_rules slide: {not args.keep_rules and data.get('delete_rules_slide', True)}")
        print(f"[DRY RUN] Total replace operations: {len(batch_ops)}")
        for op in batch_ops:
            print(f"  - {op['contains']!r} -> {op['replace_text']!r}")
        return 0

    print(f"1/3 Copying template {template_id} -> {report_title!r}...")
    copy_out = run_cmd(["gslides", "mutate", "copy", template_id, report_title])
    id_match = re.search(r"([a-zA-Z0-9_-]{20,})", copy_out)
    if not id_match:
        raise RuntimeError(f"Could not parse new presentation ID from output: {copy_out}")
    new_id = id_match.group(1)
    print(f"    Created copy: {new_id}")

    if not args.keep_rules and data.get("delete_rules_slide", True):
        print("2/3 Deleting instruction slide (ob_rules)...")
        run_cmd(["gslides", "mutate", "delete-slide", new_id, "ob_rules"])

    print(f"3/3 Applying {len(batch_ops)} text/metric replacements...")
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tmp:
        json.dump(batch_ops, tmp, ensure_ascii=False, indent=2)
        tmp_path = tmp.name

    try:
        run_cmd(["gslides", "mutate", "batch", new_id, "-f", tmp_path])
    finally:
        Path(tmp_path).unlink(missing_ok=True)

    url = f"https://docs.google.com/presentation/d/{new_id}/edit"
    print("\nDONE! Your generated report is ready:")
    print(f"  {url}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
