#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
from pathlib import Path

from ggsel_playwright_poster import (
    DEFAULT_CATEGORY_MAP,
    DEFAULT_NO_CATEGORY_OUTPUT,
    DEFAULT_PROFILE_DIR,
    DEFAULT_SHEET,
    DEFAULT_WORKBOOK,
    append_progress,
    category_map_keys,
    choose_category,
    current_category_text,
    filtered_rows,
    load_category_map,
    load_rows,
    open_create_form,
    read_progress,
    record_category_map,
    save_category_map,
    selected_category_path,
    wait_for_manual_category,
    write_no_category_queue,
)
from playwright.sync_api import sync_playwright


DEFAULT_PUBLISH_PROGRESS = Path(".ggsel_progress_seeded_from_live.jsonl")
DEFAULT_MAP_PROGRESS = Path(".ggsel_category_map_progress.jsonl")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build a reusable GGSel category map before running the main publisher.",
    )
    parser.add_argument("--input", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--sheet", default=DEFAULT_SHEET)
    parser.add_argument("--profile-dir", type=Path, default=DEFAULT_PROFILE_DIR)
    parser.add_argument("--publish-progress", type=Path, default=DEFAULT_PUBLISH_PROGRESS)
    parser.add_argument("--map-progress", type=Path, default=DEFAULT_MAP_PROGRESS)
    parser.add_argument("--category-map", type=Path, default=DEFAULT_CATEGORY_MAP)
    parser.add_argument("--no-category-output", type=Path, default=DEFAULT_NO_CATEGORY_OUTPUT)
    parser.add_argument("--start-after-title", default="")
    parser.add_argument("--include-review", action="store_true")
    parser.add_argument("--limit", type=int, default=0, help="0 means no limit.")
    return parser.parse_args()


def already_mapped(category_map: dict[str, dict], row) -> bool:
    return any(key in category_map for key in category_map_keys(row))


def run() -> int:
    args = parse_args()
    rows = load_rows(args.input, args.sheet)
    publish_progress = read_progress(args.publish_progress)
    map_progress = read_progress(args.map_progress)
    category_map = load_category_map(args.category_map)

    queue = filtered_rows(
        rows,
        start_after_title=args.start_after_title,
        include_review=args.include_review,
        progress=publish_progress,
        limit=0,
    )
    queue = [row for row in queue if row.title_ru not in map_progress and not already_mapped(category_map, row)]
    if args.limit:
        queue = queue[: args.limit]

    print(f"Rows queued for category mapping: {len(queue)}", flush=True)
    if not queue:
        return 0

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(args.profile_dir.resolve()),
            headless=False,
            viewport={"width": 1440, "height": 960},
            ignore_https_errors=True,
            args=["--disable-blink-features=AutomationControlled", "--start-maximized"],
        )
        page = context.pages[0] if context.pages else context.new_page()

        try:
            for row in queue:
                print(f"[map] {row.sheet_row} {row.title_ru}", flush=True)
                open_create_form(page)

                if choose_category(page, row):
                    payload = {
                        "title_ru": row.title_ru,
                        "status": "mapped_auto",
                        "sheet_row": row.sheet_row,
                        "reason": "Resolved automatically through GGSel API",
                        "source_rows": row.source_rows,
                    }
                    record_category_map(
                        category_map,
                        row,
                        path=selected_category_path(page),
                        display=current_category_text(page),
                        source="auto_api",
                    )
                    save_category_map(args.category_map, category_map)
                    append_progress(args.map_progress, payload)
                    map_progress[row.title_ru] = payload
                    print(f"[map] auto {row.title_ru}", flush=True)
                    continue

                decision = wait_for_manual_category(page, row)
                if decision == "continue":
                    payload = {
                        "title_ru": row.title_ru,
                        "status": "mapped_manual",
                        "sheet_row": row.sheet_row,
                        "reason": "Selected manually in browser",
                        "source_rows": row.source_rows,
                    }
                    record_category_map(
                        category_map,
                        row,
                        path=selected_category_path(page),
                        display=current_category_text(page),
                        source="manual",
                    )
                    save_category_map(args.category_map, category_map)
                    append_progress(args.map_progress, payload)
                    map_progress[row.title_ru] = payload
                    print(f"[map] manual {row.title_ru}", flush=True)
                    continue

                if decision == "skip":
                    payload = {
                        "title_ru": row.title_ru,
                        "status": "no_category",
                        "sheet_row": row.sheet_row,
                        "reason": "Category absent in GGSel during map build",
                        "source_rows": row.source_rows,
                    }
                    append_progress(args.map_progress, payload)
                    map_progress[row.title_ru] = payload
                    write_no_category_queue(args.no_category_output, rows, map_progress)
                    print(f"[map] no category {row.title_ru}", flush=True)
                    continue

                if decision == "quit":
                    print("[map] stopped by user.", flush=True)
                    return 130
        finally:
            save_category_map(args.category_map, category_map)
            write_no_category_queue(args.no_category_output, rows, map_progress)
            context.close()

    return 0


if __name__ == "__main__":
    raise SystemExit(run())
