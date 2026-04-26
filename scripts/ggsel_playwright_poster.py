#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
import time
import urllib.parse
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional

from openpyxl import Workbook, load_workbook
from playwright.sync_api import (
    Error as PlaywrightError,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)


DEFAULT_WORKBOOK = Path("ggsel_automation_upload.xlsx")
DEFAULT_SHEET = "Automation"
DEFAULT_PROFILE_DIR = Path(".ggsel_playwright_profile")
DEFAULT_PROGRESS_FILE = Path(".ggsel_progress.jsonl")
DEFAULT_PARAM_DIR = Path(".ggsel_runtime/params")
DEFAULT_SCREENSHOT_DIR = Path(".ggsel_runtime/failures")
DEFAULT_MANUAL_OUTPUT = Path(".ggsel_manual_needed.xlsx")
DEFAULT_NO_CATEGORY_OUTPUT = Path(".ggsel_without_category.xlsx")
DEFAULT_CATEGORY_MAP = Path(".ggsel_category_map.json")
DEFAULT_START_AFTER = "👾 Disney Dreamlight Valley PS4/PS5 П2 П3"
BASE_URL = "https://seller.ggsel.com"


@dataclass
class OfferRow:
    sheet_row: int
    status: str
    title_ru: str
    title_en: str
    category_primary: str
    category_secondary: str
    description_ru: str
    description_en: str
    cover_path: Path
    price_p2: int
    modifier_p3: int
    price_p3: int
    has_ps4: bool
    has_ps5: bool
    instruction_ru: str
    instruction_en: str
    note: str
    source_rows: str


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Publish GGSel offers through Playwright with retries and progress tracking.",
    )
    parser.add_argument("--input", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--sheet", default=DEFAULT_SHEET)
    parser.add_argument("--profile-dir", type=Path, default=DEFAULT_PROFILE_DIR)
    parser.add_argument("--progress-file", type=Path, default=DEFAULT_PROGRESS_FILE)
    parser.add_argument("--param-dir", type=Path, default=DEFAULT_PARAM_DIR)
    parser.add_argument("--screenshot-dir", type=Path, default=DEFAULT_SCREENSHOT_DIR)
    parser.add_argument("--manual-output", type=Path, default=DEFAULT_MANUAL_OUTPUT)
    parser.add_argument("--no-category-output", type=Path, default=DEFAULT_NO_CATEGORY_OUTPUT)
    parser.add_argument("--category-map", type=Path, default=DEFAULT_CATEGORY_MAP)
    parser.add_argument("--limit", type=int, default=0, help="0 means no limit.")
    parser.add_argument(
        "--start-after-title",
        default=DEFAULT_START_AFTER,
        help="Skip rows through this exact RU title before starting.",
    )
    parser.add_argument(
        "--include-review",
        action="store_true",
        help="Include rows with status other than 'ready'.",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run browser headless. Only use if profile is already authenticated.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Fill the form and stop before publishing.",
    )
    parser.add_argument(
        "--max-attempts",
        type=int,
        default=4,
        help="Attempts per offer before marking it as error.",
    )
    parser.add_argument(
        "--category-mode",
        choices=("auto", "manual"),
        default="auto",
        help="auto: choose category through API, manual: wait for you to pick it in browser.",
    )
    return parser.parse_args()


def to_bool(value: object) -> bool:
    if isinstance(value, str):
        return value.strip().lower() in {"yes", "true", "1"}
    return bool(value)


def to_int(value: object) -> int:
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return int(round(float(value)))
    text = str(value).replace(" ", "").replace(",", ".").strip()
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return 0
    return int(round(float(match.group())))


def load_rows(path: Path, sheet_name: str) -> list[OfferRow]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook[sheet_name]
    rows: list[OfferRow] = []
    for row_idx in range(2, sheet.max_row + 1):
        title_ru = str(sheet.cell(row_idx, 2).value or "").strip()
        if not title_ru:
            continue
        rows.append(
            OfferRow(
                sheet_row=row_idx,
                status=str(sheet.cell(row_idx, 1).value or "").strip(),
                title_ru=title_ru,
                title_en=str(sheet.cell(row_idx, 3).value or "").strip(),
                category_primary=str(sheet.cell(row_idx, 4).value or "").strip(),
                category_secondary=str(sheet.cell(row_idx, 5).value or "").strip(),
                description_ru=str(sheet.cell(row_idx, 6).value or "").strip(),
                description_en=str(sheet.cell(row_idx, 7).value or "").strip(),
                cover_path=Path(str(sheet.cell(row_idx, 8).value or "").strip()),
                price_p2=to_int(sheet.cell(row_idx, 9).value),
                modifier_p3=to_int(sheet.cell(row_idx, 10).value),
                price_p3=to_int(sheet.cell(row_idx, 11).value),
                has_ps4=to_bool(sheet.cell(row_idx, 12).value),
                has_ps5=to_bool(sheet.cell(row_idx, 13).value),
                instruction_ru=str(sheet.cell(row_idx, 14).value or "").strip(),
                instruction_en=str(sheet.cell(row_idx, 15).value or "").strip(),
                note=str(sheet.cell(row_idx, 16).value or "").strip(),
                source_rows=str(sheet.cell(row_idx, 17).value or "").strip(),
            )
        )
    return rows


def read_progress(path: Path) -> dict[str, dict]:
    if not path.exists():
        return {}
    records: dict[str, dict] = {}
    with path.open("r", encoding="utf-8") as handle:
        for line in handle:
            line = line.strip()
            if not line:
                continue
            payload = json.loads(line)
            records[payload["title_ru"]] = payload
    return records


def append_progress(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(payload, ensure_ascii=False) + "\n")


def load_category_map(path: Path) -> dict[str, dict]:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return {}


def save_category_map(path: Path, category_map: dict[str, dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(category_map, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8")


def write_manual_queue(path: Path, rows: Iterable[OfferRow], progress: dict[str, dict]) -> None:
    failed_statuses = {"skipped", "error"}
    write_status_queue(path, rows, progress, statuses=failed_statuses, sheet_name="Manual")


def write_no_category_queue(path: Path, rows: Iterable[OfferRow], progress: dict[str, dict]) -> None:
    write_status_queue(path, rows, progress, statuses={"no_category"}, sheet_name="NoCategory")


def write_status_queue(
    path: Path,
    rows: Iterable[OfferRow],
    progress: dict[str, dict],
    *,
    statuses: set[str],
    sheet_name: str,
) -> None:
    indexed_rows = {row.title_ru: row for row in rows}
    pending = [
        indexed_rows[title]
        for title, payload in progress.items()
        if payload.get("status") in statuses and title in indexed_rows
    ]
    pending.sort(key=lambda row: row.sheet_row)

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(
        [
            "status",
            "reason",
            "sheet_row",
            "title_ru",
            "title_en",
            "category_primary",
            "category_secondary",
            "description_ru",
            "description_en",
            "cover_path",
            "price_p2",
            "modifier_p3",
            "price_p3",
            "has_ps4",
            "has_ps5",
            "instruction_ru",
            "instruction_en",
            "note",
            "source_rows",
        ]
    )
    for row in pending:
        payload = progress[row.title_ru]
        ws.append(
            [
                payload.get("status", ""),
                payload.get("reason", ""),
                row.sheet_row,
                row.title_ru,
                row.title_en,
                row.category_primary,
                row.category_secondary,
                row.description_ru,
                row.description_en,
                str(row.cover_path),
                row.price_p2,
                row.modifier_p3,
                row.price_p3,
                "yes" if row.has_ps4 else "no",
                "yes" if row.has_ps5 else "no",
                row.instruction_ru,
                row.instruction_en,
                row.note,
                row.source_rows,
            ]
        )
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def filtered_rows(
    rows: Iterable[OfferRow],
    *,
    start_after_title: str,
    include_review: bool,
    progress: dict[str, dict],
    limit: int,
) -> list[OfferRow]:
    selected: list[OfferRow] = []
    start_after_pending = bool(start_after_title)
    terminal_statuses = {"created", "skipped", "no_category"}
    for row in rows:
        if not include_review and row.status != "ready":
            continue
        if start_after_pending:
            if row.title_ru == start_after_title:
                start_after_pending = False
            continue
        if row.title_ru in progress and progress[row.title_ru].get("status") in terminal_statuses:
            continue
        selected.append(row)
        if limit and len(selected) >= limit:
            break
    return selected


def ensure_login(page: Page, *, headless: bool) -> None:
    navigate(page, f"{BASE_URL}/offers")
    if "/auth/login" not in page.url:
        return
    if headless:
        raise RuntimeError("Profile is not authenticated and headless mode was requested.")
    print("Open browser window, sign in to seller.ggsel.com, then press Enter here.", flush=True)
    page.bring_to_front()
    input()
    navigate(page, f"{BASE_URL}/offers")
    if "/auth/login" in page.url:
        raise RuntimeError("Still on the login page after manual sign-in.")


def navigate(page: Page, url: str, *, attempts: int = 4) -> None:
    last_error: Optional[Exception] = None
    for attempt in range(1, attempts + 1):
        try:
            page.goto(url, wait_until="commit", timeout=45000)
            page.wait_for_timeout(3000)
            return
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            print(f"[nav] failed {url} attempt {attempt}: {exc!r}", flush=True)
            time.sleep(2)
    assert last_error is not None
    raise last_error


def click_visible_text(page: Page, text: str, *, exact: bool = True, timeout_ms: int = 8000) -> bool:
    locator = page.get_by_text(text, exact=exact)
    try:
        count = locator.count()
    except Exception:  # noqa: BLE001
        count = 0
    for idx in range(count):
        candidate = locator.nth(idx)
        try:
            if candidate.is_visible(timeout=1000):
                candidate.click(timeout=timeout_ms)
                return True
        except Exception:  # noqa: BLE001
            continue
    return False


def wait_for_any_text(page: Page, texts: Iterable[str], *, timeout_seconds: float = 10.0) -> bool:
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        body_text = page.locator("body").inner_text()
        if any(text in body_text for text in texts):
            return True
        page.wait_for_timeout(500)
    return False


def open_create_form(page: Page) -> None:
    last_error: Optional[Exception] = None
    for attempt in range(1, 6):
        try:
            navigate(page, f"{BASE_URL}/offers/create")
            if "/offers/create" not in page.url:
                navigate(page, f"{BASE_URL}/offers")
                if "/offers" not in page.url:
                    click_visible_text(page, "Товары")
                    page.wait_for_timeout(2000)
                page.get_by_role("button", name="Создать товар").click(timeout=15000)
            page.locator("#categories").wait_for(timeout=30000)
            wait_for_any_text(page, ["Новый товар", "Категория размещения"], timeout_seconds=8)
            return
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            print(f"[form] open create failed attempt {attempt}: {exc!r}", flush=True)
            time.sleep(3)
    assert last_error is not None
    raise last_error


def choose_category(page: Page, row: OfferRow) -> bool:
    search_terms = [row.category_primary]
    if row.category_secondary and row.category_secondary != row.category_primary:
        search_terms.append(row.category_secondary)

    for term in search_terms:
        # если ggsel опять устроил цирк с категориями, идем через их api и пинаем react напрямую.
        path = resolve_category_path(page, term)
        if not path:
            continue
        set_category_path(page, path)
        page.wait_for_timeout(400)
        category_value = page.locator("#categories").get_attribute("value") or ""
        if category_value == ",".join(str(part) for part in path):
            return True
    return False


def choose_category_from_map(page: Page, category_map: dict[str, dict], row: OfferRow) -> bool:
    payload = get_category_map_entry(category_map, row)
    if not payload:
        return False
    raw_path = payload.get("path") or []
    try:
        path = [int(part) for part in raw_path]
    except (TypeError, ValueError):
        return False
    set_category_path(page, path)
    page.wait_for_timeout(400)
    category_value = page.locator("#categories").get_attribute("value") or ""
    return category_value == ",".join(str(part) for part in path)


def current_category_value(page: Page) -> str:
    return (page.locator("#categories").get_attribute("value") or "").strip()


def current_category_text(page: Page) -> str:
    return page.locator("#categories").inner_text().strip()


def is_category_selected(page: Page) -> bool:
    value = current_category_value(page)
    category_text = current_category_text(page)
    return len([part for part in value.split(",") if part.strip()]) >= 4 or "PlayStation" in category_text


def wait_for_manual_category(page: Page, row: OfferRow) -> str:
    print(
        "\n".join(
            [
                f"[category] {row.title_ru}",
                f"  primary: {row.category_primary}",
                f"  secondary: {row.category_secondary or '-'}",
                "  выбери категорию в браузере вручную.",
                "  Enter/c = продолжить, s = нет категории, q = остановить прогон",
            ]
        ),
        flush=True,
    )
    page.bring_to_front()
    while True:
        answer = input("> ").strip().lower()
        if answer in {"", "c", "с"}:
            if not is_category_selected(page):
                print("Категория пока не выбрана. Выбери ее в браузере или нажми s/q.", flush=True)
                continue
            print(f"[category] selected: {current_category_text(page)}", flush=True)
            return "continue"
        if answer in {"s", "ы"}:
            return "skip"
        if answer in {"q", "й"}:
            return "quit"
        print("Непонятная команда. Используй Enter/c, s или q.", flush=True)


def selected_category_path(page: Page) -> list[int]:
    value = current_category_value(page)
    path: list[int] = []
    for part in value.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            path.append(int(part))
        except ValueError:
            continue
    return path


def normalize_category_title(value: str) -> str:
    return re.sub(r"[^a-zа-я0-9]+", "", value.lower(), flags=re.IGNORECASE)


def title_without_emoji(value: str) -> str:
    return re.sub(r"^👾\s*", "", value).strip()


def category_map_keys(row: OfferRow) -> list[str]:
    raw_values = [
        row.category_primary,
        row.category_secondary,
        title_without_emoji(row.title_ru),
        title_without_emoji(row.title_en),
    ]
    keys: list[str] = []
    seen: set[str] = set()
    for value in raw_values:
        normalized = normalize_category_title(value or "")
        if normalized and normalized not in seen:
            seen.add(normalized)
            keys.append(normalized)
    return keys


def get_category_map_entry(category_map: dict[str, dict], row: OfferRow) -> Optional[dict]:
    for key in category_map_keys(row):
        payload = category_map.get(key)
        if payload:
            return payload
    return None


def record_category_map(
    category_map: dict[str, dict],
    row: OfferRow,
    *,
    path: list[int],
    display: str,
    source: str,
) -> None:
    payload = {
        "path": path,
        "display": display,
        "source": source,
        "title_ru": row.title_ru,
        "category_primary": row.category_primary,
        "category_secondary": row.category_secondary,
    }
    for key in category_map_keys(row):
        category_map[key] = payload


def fetch_json(page: Page, url: str) -> dict:
    response = page.evaluate(
        """async (url) => {
            const res = await fetch(url, { credentials: "include" });
            const text = await res.text();
            return { status: res.status, text };
        }""",
        url,
    )
    if int(response["status"]) >= 400:
        raise RuntimeError(f"Category API request failed {response['status']} for {url}")
    try:
        return json.loads(response["text"])
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"Category API returned invalid JSON for {url}") from exc


def resolve_game_category(page: Page, term: str) -> Optional[dict]:
    query = urllib.parse.quote(term)
    payload = fetch_json(page, f"{BASE_URL}/api/v1/categories/search?q={query}&page=1&limit=20")
    items = payload.get("data") or []
    normalized_term = normalize_category_title(term)

    exact = [
        item
        for item in items
        if str(item.get("title_with_ancestors") or "").startswith("Игры > ")
        and normalize_category_title(str(item.get("title") or "")) == normalized_term
    ]
    if exact:
        return exact[0]

    prefixed = [
        item
        for item in items
        if str(item.get("title_with_ancestors") or "").startswith("Игры > ")
        and normalized_term in normalize_category_title(str(item.get("title") or ""))
    ]
    if prefixed:
        return prefixed[0]
    return None


def resolve_child_by_title(page: Page, parent_id: int, title: str) -> Optional[dict]:
    payload = fetch_json(page, f"{BASE_URL}/api/v1/categories?parent_id={parent_id}&limit=100&page=1")
    items = payload.get("data") or []
    normalized_title = normalize_category_title(title)
    for item in items:
        if normalize_category_title(str(item.get("title") or "")) == normalized_title:
            return item
    return None


def resolve_category_path(page: Page, term: str) -> Optional[list[int]]:
    game = resolve_game_category(page, term)
    if not game:
        return None
    game_id = int(game["id"])
    accounts = resolve_child_by_title(page, game_id, "Аккаунты")
    if not accounts:
        return None
    playstation = resolve_child_by_title(page, int(accounts["id"]), "PlayStation")
    if not playstation:
        return None
    ancestor_ids = [int(part) for part in game.get("ancestor_ids") or []]
    return ancestor_ids + [game_id, int(accounts["id"]), int(playstation["id"])]


def set_category_path(page: Page, path: list[int]) -> None:
    page.locator("#categories").evaluate(
        """(el, path) => {
            const key = Object.keys(el).find((item) => item.startsWith("__reactProps$"));
            if (!key) {
                throw new Error("React props key not found for category component");
            }
            const props = el[key];
            if (!props || typeof props.onChange !== "function") {
                throw new Error("Category component onChange is not available");
            }
            props.onChange(path);
        }""",
        path,
    )


def set_step1(
    page: Page,
    row: OfferRow,
    *,
    category_mode: str,
    category_map: dict[str, dict],
    category_map_path: Path,
) -> str:
    category_selected = choose_category_from_map(page, category_map, row)

    if not category_selected and category_mode == "auto":
        category_selected = choose_category(page, row)
        if category_selected:
            record_category_map(
                category_map,
                row,
                path=selected_category_path(page),
                display=current_category_text(page),
                source="auto_api",
            )
            save_category_map(category_map_path, category_map)

    if not category_selected and category_mode == "auto":
        raise LookupError(f"Category not found for {row.title_ru}")

    if not category_selected and category_mode == "manual":
        decision = wait_for_manual_category(page, row)
        if decision != "continue":
            return decision
        record_category_map(
            category_map,
            row,
            path=selected_category_path(page),
            display=current_category_text(page),
            source="manual",
        )
        save_category_map(category_map_path, category_map)
    elif category_selected and category_mode == "manual":
        print(f"[category] reused from map: {current_category_text(page)}", flush=True)

    select_language_tab(page, "RU")
    page.locator("#titleRu").fill(row.title_ru)
    fill_first_visible(page.locator("textarea"), row.description_ru)

    select_language_tab(page, "EN")
    page.locator("#titleEn").fill(row.title_en)
    fill_first_visible(page.locator("textarea"), row.description_en)

    file_inputs = page.locator('input[type="file"]')
    file_inputs.nth(0).set_input_files(str(row.cover_path))
    file_inputs.nth(1).set_input_files(str(row.cover_path))
    page.wait_for_timeout(1500)

    page.locator('input[value="Manual"]').check(force=True)
    page.wait_for_timeout(300)

    delivery_switch = page.locator("#deliveryKind")
    if delivery_switch.count():
        aria_checked = delivery_switch.get_attribute("aria-checked")
        if aria_checked == "true":
            delivery_switch.click()
            page.wait_for_timeout(300)

    segmented = page.locator('input.ant-segmented-item-input')
    if segmented.count():
        segmented.nth(0).check(force=True)

    click_next(page)
    return "continue"


def select_language_tab(page: Page, label: str) -> None:
    tab = page.get_by_role("tab", name=label)
    tab.click(timeout=10000)
    page.wait_for_timeout(300)


def fill_first_visible(locator, value: str) -> None:
    for idx in range(locator.count()):
        candidate = locator.nth(idx)
        if candidate.is_visible():
            candidate.fill(value)
            return
    raise RuntimeError("No visible editable field found.")


def generate_params_csv(row: OfferRow, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    filename = re.sub(r"[^A-Za-z0-9._-]+", "_", row.title_ru)[:80] or f"row_{row.sheet_row}"
    path = output_dir / f"{row.sheet_row:04d}_{filename}.csv"
    platform_rows: list[list[object]] = []
    platform_defaults = []
    if row.has_ps4:
        platform_defaults.append("ps4")
    if row.has_ps5:
        platform_defaults.append("ps5")
    platform_default = "ps5" if row.has_ps5 else "ps4"

    rows_to_write = [
        [
            "",
            "radio_button",
            "Вариант использования",
            "Usage variation",
            "true",
            "false",
            "false",
            "",
            "П2 (игра на выданном профиле)",
            "P2 – play on the given profile",
            "true",
            "increase",
            "0",
            "fixed",
        ],
        [
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "П3 – активация на Ваш личный профиль",
            "P3 – activation on your own profile",
            "false",
            "increase",
            str(row.modifier_p3),
            "fixed",
        ],
    ]

    first_platform = True
    for variant_key, title in (("ps4", "PlayStation 4"), ("ps5", "PlayStation 5")):
        available = (variant_key == "ps4" and row.has_ps4) or (variant_key == "ps5" and row.has_ps5)
        if not available:
            continue
        if first_platform:
            platform_rows.append(
                [
                    "",
                    "radio_button",
                    "Платформа",
                    "Platform",
                    "true",
                    "false",
                    "false",
                    "",
                    title,
                    title,
                    "true" if variant_key == platform_default else "false",
                    "increase",
                    "0",
                    "fixed",
                ]
            )
            first_platform = False
        else:
            platform_rows.append(
                [
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    title,
                    title,
                    "true" if variant_key == platform_default else "false",
                    "increase",
                    "0",
                    "fixed",
                ]
            )
    rows_to_write.extend(platform_rows)

    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        # руками это ковырять - то еще дерьмо, поэтому параметры просто заливаем csv'шкой.
        writer.writerow(
            [
                "parameter_id",
                "kind",
                "title_ru",
                "title_en",
                "required",
                "hide_price_modifier",
                "splitted_products",
                "variant_id",
                "variant_title_ru",
                "variant_title_en",
                "default",
                "impact_variant",
                "price",
                "discount_kind",
            ]
        )
        writer.writerows(rows_to_write)
    return path


def click_next(page: Page) -> None:
    for label in ("Сохранить и далее", "Далее"):
        try:
            page.get_by_role("button", name=label).click(timeout=10000)
            page.wait_for_timeout(2500)
            return
        except Exception:  # noqa: BLE001
            continue
    raise RuntimeError("Could not find the next-step button.")


def set_step2(page: Page, row: OfferRow, params_csv: Path) -> None:
    price_input = page.locator("#offerCost")
    if not price_input.count():
        price_input = page.locator('input.ant-input-number-input').first
    price_input.fill(str(row.price_p2))
    page.wait_for_timeout(300)

    click_visible_text(page, "Безлимитный", exact=True)
    page.wait_for_timeout(300)

    file_input = page.locator('input[type="file"]').last
    file_input.set_input_files(str(params_csv))
    page.wait_for_timeout(3000)

    body_text = page.locator("body").inner_text()
    if "Вариант использования" not in body_text or "Платформа" not in body_text:
        raise RuntimeError("Parameter CSV upload did not materialize the expected parameter rows.")

    click_next(page)


def set_step3(page: Page, row: OfferRow, *, dry_run: bool) -> None:
    select_language_tab(page, "RU")
    fill_first_visible(page.locator('textarea[placeholder="Добавьте инструкцию"]'), row.instruction_ru)

    select_language_tab(page, "EN")
    fill_first_visible(page.locator('textarea[placeholder="Добавьте инструкцию"]'), row.instruction_en)
    page.wait_for_timeout(500)

    if dry_run:
        return

    page.get_by_role("button", name="Опубликовать").click(timeout=10000)
    page.wait_for_timeout(5000)


def publish_offer(
    page: Page,
    row: OfferRow,
    *,
    args: argparse.Namespace,
    category_map: dict[str, dict],
) -> dict:
    params_csv = generate_params_csv(row, args.param_dir)
    open_create_form(page)
    step1_result = set_step1(
        page,
        row,
        category_mode=args.category_mode,
        category_map=category_map,
        category_map_path=args.category_map,
    )
    if step1_result == "skip":
        return {
            "title_ru": row.title_ru,
            "status": "no_category",
            "sheet_row": row.sheet_row,
            "reason": "Manual skip: category missing in GGSel",
            "url": page.url,
            "source_rows": row.source_rows,
        }
    if step1_result == "quit":
        raise KeyboardInterrupt
    set_step2(page, row, params_csv)
    set_step3(page, row, dry_run=args.dry_run)
    return {
        "title_ru": row.title_ru,
        "status": "created" if not args.dry_run else "dry_run",
        "sheet_row": row.sheet_row,
        "url": page.url,
        "source_rows": row.source_rows,
    }


def save_failure_artifacts(page: Page, row: OfferRow, screenshot_dir: Path) -> Optional[Path]:
    screenshot_dir.mkdir(parents=True, exist_ok=True)
    filename = re.sub(r"[^A-Za-z0-9._-]+", "_", row.title_ru)[:80] or f"row_{row.sheet_row}"
    path = screenshot_dir / f"{row.sheet_row:04d}_{filename}.png"
    try:
        page.screenshot(path=str(path), full_page=True)
        return path
    except Exception:  # noqa: BLE001
        return None


def run() -> int:
    args = parse_args()
    if args.category_mode == "manual" and args.headless:
        raise SystemExit("--category-mode manual requires a visible browser, remove --headless.")
    rows = load_rows(args.input, args.sheet)
    progress = read_progress(args.progress_file)
    category_map = load_category_map(args.category_map)
    queue = filtered_rows(
        rows,
        start_after_title=args.start_after_title,
        include_review=args.include_review,
        progress=progress,
        limit=args.limit,
    )

    print(f"Rows queued: {len(queue)}", flush=True)
    if not queue:
        return 0

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(args.profile_dir.resolve()),
            headless=args.headless,
            viewport={"width": 1440, "height": 960},
            ignore_https_errors=True,
            args=["--disable-blink-features=AutomationControlled", "--start-maximized"],
        )
        page = context.pages[0] if context.pages else context.new_page()

        try:
            ensure_login(page, headless=args.headless)

            for row in queue:
                print(f"[offer] {row.sheet_row} {row.title_ru}", flush=True)
                last_error: Optional[Exception] = None
                for attempt in range(1, args.max_attempts + 1):
                    try:
                        payload = publish_offer(page, row, args=args, category_map=category_map)
                        append_progress(args.progress_file, payload)
                        progress[row.title_ru] = payload
                        write_no_category_queue(args.no_category_output, rows, progress)
                        if payload["status"] == "no_category":
                            print(f"[offer] no category {row.title_ru}", flush=True)
                        else:
                            print(f"[offer] success {row.title_ru} -> {payload['url']}", flush=True)
                        break
                    except KeyboardInterrupt:
                        print("[run] stopped by user during manual category selection.", flush=True)
                        return 130
                    except LookupError as exc:
                        payload = {
                            "title_ru": row.title_ru,
                            "status": "skipped",
                            "sheet_row": row.sheet_row,
                            "reason": str(exc),
                            "source_rows": row.source_rows,
                        }
                        append_progress(args.progress_file, payload)
                        progress[row.title_ru] = payload
                        write_manual_queue(args.manual_output, rows, progress)
                        write_no_category_queue(args.no_category_output, rows, progress)
                        print(f"[offer] skipped {row.title_ru}: {exc}", flush=True)
                        last_error = None
                        break
                    except (PlaywrightTimeoutError, PlaywrightError, RuntimeError) as exc:
                        last_error = exc
                        screenshot = save_failure_artifacts(page, row, args.screenshot_dir)
                        print(
                            f"[offer] attempt {attempt} failed for {row.title_ru}: {exc!r}"
                            + (f" screenshot={screenshot}" if screenshot else ""),
                            flush=True,
                        )
                        time.sleep(3)
                else:
                    payload = {
                        "title_ru": row.title_ru,
                        "status": "error",
                        "sheet_row": row.sheet_row,
                        "reason": repr(last_error),
                        "source_rows": row.source_rows,
                    }
                    append_progress(args.progress_file, payload)
                    progress[row.title_ru] = payload
                    write_manual_queue(args.manual_output, rows, progress)
                    write_no_category_queue(args.no_category_output, rows, progress)
                    print(f"[offer] error {row.title_ru}: {last_error!r}", flush=True)
        finally:
            write_manual_queue(args.manual_output, rows, progress)
            write_no_category_queue(args.no_category_output, rows, progress)
            save_category_map(args.category_map, category_map)
            if args.dry_run:
                print("Dry run finished. Browser context stays useful only while this process is running.", flush=True)
            context.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(run())
