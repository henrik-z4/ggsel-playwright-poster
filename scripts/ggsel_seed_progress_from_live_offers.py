#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright


BASE_URL = "https://seller.ggsel.com"
DEFAULT_PROFILE_DIR = Path("/tmp/ggsel-playwright-profile")
DEFAULT_WORKBOOK = Path("ggsel_automation_upload.xlsx")
DEFAULT_SHEET = "Automation"
DEFAULT_OUTPUT = Path(".ggsel_progress_seeded_from_live.jsonl")
DEFAULT_REPORT = Path(".ggsel_live_offer_titles.json")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Seed a progress file from already published live GGSel offers.",
    )
    parser.add_argument("--profile-dir", type=Path, default=DEFAULT_PROFILE_DIR)
    parser.add_argument("--input", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--sheet", default=DEFAULT_SHEET)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT)
    parser.add_argument("--headless", action="store_true")
    return parser.parse_args()


def load_workbook_rows(path: Path, sheet_name: str) -> list[dict]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook[sheet_name]
    rows: list[dict] = []
    for row_idx in range(2, sheet.max_row + 1):
        title_ru = str(sheet.cell(row_idx, 2).value or "").strip()
        if not title_ru:
            continue
        rows.append(
            {
                "sheet_row": row_idx,
                "title_ru": title_ru,
                "status": str(sheet.cell(row_idx, 1).value or "").strip(),
                "source_rows": str(sheet.cell(row_idx, 17).value or "").strip(),
            }
        )
    return rows


def normalize_title(value: str) -> str:
    return " ".join(value.casefold().split())


def ensure_logged_in(page, *, headless: bool) -> None:
    page.goto(f"{BASE_URL}/offers", wait_until="domcontentloaded", timeout=45000)
    page.wait_for_timeout(2000)
    if "/auth/login" not in page.url:
        return
    if headless:
        raise RuntimeError("profile is not authenticated; rerun once without --headless")
    print("Авторизуйся в seller.ggsel.com в открывшемся окне и нажми Enter.", flush=True)
    input()
    page.goto(f"{BASE_URL}/offers", wait_until="domcontentloaded", timeout=45000)
    if "/auth/login" in page.url:
        raise RuntimeError("login is still not complete")


def fetch_json(page, url: str) -> dict:
    result = page.evaluate(
        """async (url) => {
            const response = await fetch(url, { credentials: "include" });
            const text = await response.text();
            return { status: response.status, text };
        }""",
        url,
    )
    if int(result["status"]) >= 400:
        raise RuntimeError(f"fetch failed {result['status']} for {url}")
    return json.loads(result["text"])


def fetch_live_offers(page) -> list[dict]:
    offers: list[dict] = []
    seen_ids: set[int] = set()
    page_num = 1
    while True:
        payload = fetch_json(
            page,
            f"{BASE_URL}/api/v1/offers?page={page_num}&status=active&search=&autoselling=&rows=100&sort=",
        )
        data = payload.get("data") or []
        if not data:
            break
        new_count = 0
        for item in data:
            offer_id = int(item["id"])
            if offer_id in seen_ids:
                continue
            seen_ids.add(offer_id)
            offers.append(item)
            new_count += 1
        if new_count == 0:
            break
        page_num += 1
    return offers


def run() -> int:
    args = parse_args()
    workbook_rows = load_workbook_rows(args.input, args.sheet)
    by_title = {row["title_ru"]: row for row in workbook_rows}
    by_title_normalized = {normalize_title(row["title_ru"]): row for row in workbook_rows}

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(args.profile_dir),
            headless=args.headless,
            viewport={"width": 1440, "height": 960},
            ignore_https_errors=True,
            args=["--disable-blink-features=AutomationControlled", "--start-maximized"],
        )
        page = context.pages[0] if context.pages else context.new_page()
        try:
            ensure_logged_in(page, headless=args.headless)
            live_offers = fetch_live_offers(page)
        finally:
            context.close()

    seeded: list[dict] = []
    unmatched: list[dict] = []
    for offer in live_offers:
        title = str(offer.get("title") or "").strip()
        matched = by_title.get(title)
        if not matched:
            matched = by_title_normalized.get(normalize_title(title))
        if not matched:
            unmatched.append(
                {
                    "title": title,
                    "offer_id": int(offer["id"]),
                    "ggsel_id": offer.get("ggsel_id"),
                }
            )
            continue
        seeded.append(
            {
                "title_ru": matched["title_ru"],
                "status": "created",
                "sheet_row": matched["sheet_row"],
                "url": offer.get("ggsel_product_url") or "",
                "source_rows": matched["source_rows"],
                "offer_id": int(offer["id"]),
                "ggsel_id": offer.get("ggsel_id"),
                "live_title": title,
            }
        )

    args.output.write_text(
        "\n".join(json.dumps(row, ensure_ascii=False) for row in seeded) + ("\n" if seeded else ""),
        encoding="utf-8",
    )
    args.report.write_text(
        json.dumps(
            {
                "live_offer_count": len(live_offers),
                "seeded_count": len(seeded),
                "unmatched_count": len(unmatched),
                "unmatched": unmatched,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    print(f"live_offers={len(live_offers)} seeded={len(seeded)} unmatched={len(unmatched)}")
    print(f"progress: {args.output}")
    print(f"report: {args.report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(run())
