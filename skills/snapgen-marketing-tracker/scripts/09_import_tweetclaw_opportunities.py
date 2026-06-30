#!/usr/bin/env python3
"""
Import TweetClaw search or monitor CSV rows into a marketing tracker workbook.

Usage:
    python3 scripts/09_import_tweetclaw_opportunities.py tracker.xlsx tweetclaw.csv

The importer is intentionally forgiving about column names so exports from
TweetClaw, X/Twitter search tools, or hand-curated CSV files can seed the same
reply review queue.
"""

from __future__ import annotations

import csv
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill


SHEET_NAME = "TweetClaw Opportunities"
HEADERS = [
    "Source",
    "Query",
    "Author",
    "URL",
    "Text",
    "Metrics",
    "Intent",
    "Reply angle",
    "Status",
]

FIELD_ALIASES = {
    "query": ("query", "keyword", "search", "search_query"),
    "author": ("author", "author_handle", "username", "screen_name", "handle"),
    "url": ("url", "tweet_url", "post_url", "link", "permalink"),
    "text": ("text", "tweet_text", "full_text", "body", "content"),
    "likes": ("likes", "like_count", "favorite_count"),
    "replies": ("replies", "reply_count", "comment_count"),
    "retweets": ("retweets", "retweet_count", "repost_count"),
    "created_at": ("created_at", "posted_at", "timestamp", "date"),
}


def normalize_header(value: str) -> str:
    return value.strip().lower().replace(" ", "_").replace("-", "_")


def get_value(row: dict[str, str], field: str) -> str:
    for alias in FIELD_ALIASES[field]:
        value = row.get(alias, "").strip()
        if value:
            return value
    return ""


def metric_summary(row: dict[str, str]) -> str:
    parts = []
    for label, field in (("likes", "likes"), ("replies", "replies"), ("retweets", "retweets")):
        value = get_value(row, field)
        if value:
            parts.append(f"{label}: {value}")
    created_at = get_value(row, "created_at")
    if created_at:
        parts.append(f"posted: {created_at}")
    return "; ".join(parts)


def intent_for(row: dict[str, str]) -> str:
    query = get_value(row, "query").lower()
    text = get_value(row, "text").lower()
    combined = f"{query} {text}"
    if any(term in combined for term in ("alternative", "replace", "switch from", "looking for")):
        return "Search intent"
    if any(term in combined for term in ("launch", "ship", "build in public", "what are you building")):
        return "Builder thread"
    if any(term in combined for term in ("feedback", "roast", "review my")):
        return "Feedback request"
    return "Conversation"


def reply_angle(intent: str) -> str:
    if intent == "Search intent":
        return "Mention the product fit, then ask one qualifying question."
    if intent == "Builder thread":
        return "Reply with a concrete shipping update and one metric."
    if intent == "Feedback request":
        return "Offer a specific observation before sharing a link."
    return "Add a useful point, then invite a short follow-up."


def load_rows(csv_path: Path) -> list[dict[str, str]]:
    with csv_path.open(newline="", encoding="utf-8-sig") as csv_file:
        reader = csv.DictReader(csv_file)
        if reader.fieldnames is None:
            raise ValueError("CSV must include a header row")
        normalized_names = [normalize_header(name) for name in reader.fieldnames]
        rows = []
        for raw_row in reader:
            normalized = {
                normalized_name: (raw_row.get(original_name) or "")
                for original_name, normalized_name in zip(reader.fieldnames, normalized_names)
            }
            if get_value(normalized, "text") or get_value(normalized, "url"):
                rows.append(normalized)
        return rows


def reset_sheet(workbook_path: Path):
    workbook = load_workbook(workbook_path)
    if SHEET_NAME in workbook.sheetnames:
        del workbook[SHEET_NAME]
    sheet = workbook.create_sheet(SHEET_NAME)
    sheet.append(HEADERS)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F2937")
    return workbook, sheet


def write_opportunities(workbook_path: Path, csv_path: Path) -> int:
    rows = load_rows(csv_path)
    workbook, sheet = reset_sheet(workbook_path)

    for row in rows:
        intent = intent_for(row)
        sheet.append(
            [
                "TweetClaw",
                get_value(row, "query"),
                get_value(row, "author"),
                get_value(row, "url"),
                get_value(row, "text"),
                metric_summary(row),
                intent,
                reply_angle(intent),
                "Review",
            ]
        )

    widths = [14, 24, 18, 36, 72, 32, 18, 42, 14]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[chr(64 + index)].width = width

    workbook.save(workbook_path)
    return len(rows)


def main() -> int:
    if len(sys.argv) != 3:
        print(__doc__.strip(), file=sys.stderr)
        return 2

    workbook_path = Path(sys.argv[1])
    csv_path = Path(sys.argv[2])
    if not workbook_path.exists():
        print(f"Workbook not found: {workbook_path}", file=sys.stderr)
        return 1
    if not csv_path.exists():
        print(f"CSV not found: {csv_path}", file=sys.stderr)
        return 1

    imported = write_opportunities(workbook_path, csv_path)
    print(f"Imported {imported} TweetClaw opportunity rows into {workbook_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
