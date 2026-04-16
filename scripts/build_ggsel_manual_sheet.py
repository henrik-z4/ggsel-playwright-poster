#!/usr/bin/env python3
from __future__ import annotations

import argparse
import math
import re
import sys
import urllib.parse
import zlib
import struct
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Allow running as a script from the repo root.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


SOURCE_WORKBOOK = Path("кризис_нищета_витя.xlsx")
FALLBACK_WORKBOOKS = [
    Path("gg_dermo_delau.xlsx"),
    Path("PLATIMASS.xlsx"),
    Path("crisis.xlsx"),
]
OUTPUT_WORKBOOK = Path("ggsel_manual_upload.xlsx")
ASSETS_DIR = Path("ggsel_manual_assets/covers")
PLACEHOLDER_URL = "https://dummyimage.com/600x800/0f172a/e5e7eb.png&text="
YANDEX_PUBLIC_API = "https://cloud-api.yandex.net/v1/disk/public/resources/download"

DESCRIPTION_RU = """Премиальный доступ к играм для PlayStation с первоклассным уровнем сервиса и аккуратным сопровождением на каждом этапе.

Форматы доступа:
П2 — запуск игры с выданного профиля. Это оптимальный вариант для быстрого старта и выгодной цены.
П3 — активация на вашем личном профиле. Этот вариант дает максимально комфортное использование: игра остается на вашем аккаунте, а прогресс и трофеи ведутся на вашем профиле.

После оплаты вы получаете данные аккаунта, подробную инструкцию под выбранную консоль и выбранный вариант доступа, а также полное сопровождение продавца до момента установки игры. Обычно выдача занимает от 5 минут, в периоды повышенного спроса — до 3 часов. Мы работаем ежедневно с 09:00 до 23:00 по МСК и всегда стремимся выдать игру как можно быстрее.

Правила покупки:
Изменять данные выданного аккаунта каким-либо способом строго запрещено.
После успешного оказания услуги возвраты не предусмотрены.
Совершая покупку, вы автоматически подтверждаете согласие с описанием товара и правилами продажи."""

DESCRIPTION_EN = """Premium PlayStation game access with first-class service and attentive support at every stage.

Access formats:
P2 — play on the provided profile. This is the best-value option for a fast start at a more attractive price.
P3 — activation on your own profile. This is the most comfortable option: the game stays on your account, and all progress and trophies remain on your personal profile.

After payment you receive the account credentials, detailed instructions for your selected console and access format, plus full seller guidance until the game is installed. Delivery usually takes from 5 minutes; during peak demand it may take up to 3 hours. Support is available daily from 09:00 to 23:00 MSK, and we always aim to provide the game as quickly as possible.

Purchase rules:
Changing the provided account credentials in any way is strictly forbidden.
Refunds are not available after the service has been successfully delivered.
By completing the purchase, you automatically confirm that you agree with the product description and the sale rules."""

INSTRUCTION_RU = (
    "Выберите вариант использования и платформу. После оплаты вы получите "
    "данные аккаунта, инструкцию именно под вашу консоль и выбранный формат "
    "доступа, а также полное сопровождение продавца до момента установки игры."
)

INSTRUCTION_EN = (
    "Choose the usage variation and platform. After payment you will receive "
    "the account credentials, instructions for your exact console and selected "
    "access format, plus full seller support until the game is installed."
)

PARAM1_TITLE_RU = "Вариант использования"
PARAM1_TITLE_EN = "Use variation"
PARAM1_VARIANT1_RU = "П2 (игра на выданном профиле)"
PARAM1_VARIANT2_RU = "П3 – активация на Ваш личный профиль"
PARAM1_VARIANT1_EN = "P2 – play on the given profile"
PARAM1_VARIANT2_EN = "P3 – activation on your own profile"

PARAM2_TITLE_RU = "Платформа"
PARAM2_TITLE_EN = "Platform"
PLATFORM_PS4_RU = "PlayStation 4"
PLATFORM_PS5_RU = "PlayStation 5"
PLATFORM_PS4_EN = "PlayStation 4"
PLATFORM_PS5_EN = "PlayStation 5"

SERVICE_TITLE_PATTERNS = (
    "доплат",
    "аккаунт psn",
    "аккаунт playstation",
)


@dataclass
class SourceRow:
    row_number: int
    name_ru_raw: str
    name_en_raw: str
    price_p2: float
    options_raw: Optional[str]
    image_url: Optional[str]
    title_ru: str
    title_en: str
    title_key: str
    option_ids: Optional[tuple[str, ...]]


@dataclass
class PreparedRow:
    sort_row_number: int
    title_ru: str
    description_ru: str
    cover_ru: str
    cover_en: str
    title_en: str
    description_en: str
    price_p2: float
    param1_title_ru: str
    param1_variant1_ru: str
    param1_variant2_ru: str
    param1_modifier_price: Optional[float]
    param1_title_en: str
    param1_variant1_en: str
    param1_variant2_en: str
    param2_title_ru: str
    param2_variant1_ru: str
    param2_variant2_ru: str
    param2_title_en: str
    param2_variant1_en: str
    param2_variant2_en: str
    instruction_ru: str
    instruction_en: str
    note: str
    source_rows: str


class DisjointSet:
    def __init__(self, size: int) -> None:
        self.parent = list(range(size))
        self.rank = [0] * size

    def find(self, value: int) -> int:
        if self.parent[value] != value:
            self.parent[value] = self.find(self.parent[value])
        return self.parent[value]

    def union(self, left: int, right: int) -> None:
        left_root = self.find(left)
        right_root = self.find(right)
        if left_root == right_root:
            return
        if self.rank[left_root] < self.rank[right_root]:
            self.parent[left_root] = right_root
            return
        if self.rank[left_root] > self.rank[right_root]:
            self.parent[right_root] = left_root
            return
        self.parent[right_root] = left_root
        self.rank[left_root] += 1


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build a manual GGSel workbook with local cover paths."
    )
    parser.add_argument("--input", type=Path, default=SOURCE_WORKBOOK)
    parser.add_argument("--output", type=Path, default=OUTPUT_WORKBOOK)
    parser.add_argument("--assets-dir", type=Path, default=ASSETS_DIR)
    parser.add_argument("--cover-workers", type=int, default=16)
    return parser.parse_args()


def clean_cell(value: Any) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, str):
        result = value.strip()
        return result or None
    return str(value).strip() or None


def parse_number(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return None
    return float(match.group())


def extract_first_url(value: Optional[str]) -> Optional[str]:
    if not value:
        return None
    parts = re.split(r"[\s,]+", value)
    for chunk in parts:
        chunk = chunk.strip()
        if chunk.lower().startswith("http"):
            return chunk
    return None


def strip_decorations(value: str) -> str:
    text = value
    for token in ("🎮", "🔥", "👾", "❄️", "🕹️", "💎"):
        text = text.replace(token, " ")
    return text


def normalize_platform_text(value: str) -> str:
    text = value
    text = re.sub(r"PS4\s*&\s*PS5", "PS4/PS5", text, flags=re.IGNORECASE)
    text = re.sub(r"PS4\s*и\s*PS5", "PS4/PS5", text, flags=re.IGNORECASE)
    text = re.sub(r"PS4\s*/\s*PS5", "PS4/PS5", text, flags=re.IGNORECASE)
    text = re.sub(r"PS4\s+PS5", "PS4/PS5", text, flags=re.IGNORECASE)
    return text


def strip_usage_suffix(value: str) -> str:
    text = value
    text = re.sub(r"[|/\\-]*\s*[ПP]2\s*[ПP]3\s*$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"[|/\\-]*\s*[ПP]2\s*/\s*[ПP]3\s*$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\(\s*[ПP]2\s*[ПP]3\s*\)\s*$", "", text, flags=re.IGNORECASE)
    return text


def cleanup_title(raw_value: str, *, english: bool) -> str:
    text = strip_decorations(raw_value)
    text = normalize_platform_text(text)
    text = re.sub(r"^\s*Купить\s+", "", text, flags=re.IGNORECASE)
    text = strip_usage_suffix(text)
    text = re.sub(r"\s+\|\s*$", "", text)
    text = re.sub(r"\s{2,}", " ", text).strip(" -|/")
    text = re.sub(r"\s+", " ", text).strip()
    if english:
        text = text.replace("  /", "").replace("| /", "").strip()
    return text


def title_key(value: str) -> str:
    text = value.lower()
    text = normalize_platform_text(text)
    text = re.sub(r"[^a-zа-я0-9+/]+", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def extract_option_ids_signature(raw_text: Optional[str]) -> Optional[tuple[str, ...]]:
    if not raw_text:
        return None
    ids = re.findall(r"option_[a-z]+_(\d+)", raw_text)
    return tuple(ids) if ids else None


def load_rows_from_workbook(path: Path) -> List[SourceRow]:
    workbook = load_workbook(path, data_only=True)
    worksheet = workbook.active
    rows: List[SourceRow] = []

    for row_idx in range(1, worksheet.max_row + 1):
        name_ru_raw = clean_cell(worksheet.cell(row=row_idx, column=3).value)
        if not name_ru_raw:
            continue
        price_p2 = parse_number(worksheet.cell(row=row_idx, column=6).value)
        if price_p2 is None:
            continue
        name_en_raw = clean_cell(worksheet.cell(row=row_idx, column=4).value) or name_ru_raw
        options_raw = clean_cell(worksheet.cell(row=row_idx, column=27).value)
        image_url = extract_first_url(clean_cell(worksheet.cell(row=row_idx, column=44).value))
        title_ru_value = cleanup_title(name_ru_raw, english=False)
        title_en_value = cleanup_title(name_en_raw, english=True)
        rows.append(
            SourceRow(
                row_number=row_idx,
                name_ru_raw=name_ru_raw,
                name_en_raw=name_en_raw,
                price_p2=float(price_p2),
                options_raw=options_raw,
                image_url=image_url,
                title_ru=title_ru_value,
                title_en=title_en_value,
                title_key=title_key(title_ru_value),
                option_ids=extract_option_ids_signature(options_raw),
            )
        )
    return rows


def is_service_row(row: SourceRow) -> bool:
    text = row.title_ru.lower()
    return any(pattern in text for pattern in SERVICE_TITLE_PATTERNS)


def build_components(rows: List[SourceRow]) -> List[List[SourceRow]]:
    dsu = DisjointSet(len(rows))
    option_index: Dict[tuple[str, ...], int] = {}
    title_index: Dict[str, int] = {}

    for idx, row in enumerate(rows):
        if row.option_ids:
            other = option_index.get(row.option_ids)
            if other is None:
                option_index[row.option_ids] = idx
            else:
                dsu.union(idx, other)
        if row.title_key:
            other = title_index.get(row.title_key)
            if other is None:
                title_index[row.title_key] = idx
            else:
                dsu.union(idx, other)

    groups: Dict[int, List[SourceRow]] = defaultdict(list)
    for idx, row in enumerate(rows):
        groups[dsu.find(idx)].append(row)
    return list(groups.values())


def row_quality_score(row: SourceRow) -> tuple[int, int, int, int]:
    return (
        0 if is_service_row(row) else 1,
        1 if row.image_url else 0,
        1 if row.options_raw else 0,
        -row.row_number,
    )


def build_fallback_indexes(rows: List[SourceRow]) -> tuple[Dict[tuple[str, ...], List[SourceRow]], Dict[str, List[SourceRow]]]:
    by_option_ids: Dict[tuple[str, ...], List[SourceRow]] = defaultdict(list)
    by_title: Dict[str, List[SourceRow]] = defaultdict(list)
    for row in rows:
        if row.option_ids:
            by_option_ids[row.option_ids].append(row)
        if row.title_key:
            by_title[row.title_key].append(row)
    return by_option_ids, by_title


def choose_preferred_value(values: Iterable[Optional[str]]) -> Optional[str]:
    best: Optional[str] = None
    for value in values:
        if not value:
            continue
        if best is None or len(value) > len(best):
            best = value
    return best


def enrich_component_row(
    component: List[SourceRow],
    fallback_by_option_ids: Dict[tuple[str, ...], List[SourceRow]],
    fallback_by_title: Dict[str, List[SourceRow]],
) -> tuple[SourceRow, List[str]]:
    notes: List[str] = []
    base_row = max(component, key=row_quality_score)

    image_url = choose_preferred_value(row.image_url for row in component)
    options_raw = choose_preferred_value(row.options_raw for row in component)
    option_ids = extract_option_ids_signature(options_raw) if options_raw else base_row.option_ids

    if option_ids and not image_url:
        for row in fallback_by_option_ids.get(option_ids, []):
            if row.image_url:
                image_url = row.image_url
                notes.append("cover recovered from alternate workbook")
                break

    if not options_raw and option_ids:
        for row in fallback_by_option_ids.get(option_ids, []):
            if row.options_raw:
                options_raw = row.options_raw
                notes.append("options recovered from alternate workbook")
                break

    if not image_url:
        for row in fallback_by_title.get(base_row.title_key, []):
            if row.image_url:
                image_url = row.image_url
                notes.append("cover recovered by title from alternate workbook")
                break

    if not options_raw:
        for row in fallback_by_title.get(base_row.title_key, []):
            if row.options_raw:
                options_raw = row.options_raw
                notes.append("options recovered by title from alternate workbook")
                break

    enriched = SourceRow(
        row_number=min(row.row_number for row in component),
        name_ru_raw=base_row.name_ru_raw,
        name_en_raw=base_row.name_en_raw,
        price_p2=base_row.price_p2,
        options_raw=options_raw,
        image_url=image_url,
        title_ru=base_row.title_ru,
        title_en=base_row.title_en,
        title_key=base_row.title_key,
        option_ids=extract_option_ids_signature(options_raw) if options_raw else option_ids,
    )
    return enriched, notes


def split_variants(raw_text: Optional[str]) -> List[Dict[str, Any]]:
    if not raw_text:
        return []
    blocks = [block.strip() for block in re.split(r"\n\s*\n", raw_text) if block.strip()]
    parsed: List[Dict[str, Any]] = []

    for block in blocks:
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        if not lines:
            continue
        labels: List[Dict[str, Any]] = []
        for line in lines[1:]:
            if not line.startswith(("-", "•")):
                continue
            text = line.lstrip("-• ").strip()
            match = re.match(r"^(?P<label>.+?)(?:\((?P<price>[^)]+)\))?$", text)
            if not match:
                continue
            label = match.group("label").strip()
            price_text = match.group("price")
            labels.append(
                {
                    "label": label,
                    "price": parse_number(price_text) if price_text else None,
                }
            )
        if labels:
            parsed.append({"labels": labels})
    return parsed


def infer_usage_modifier(price_p2: float, options_raw: Optional[str]) -> tuple[Optional[float], List[str]]:
    notes: List[str] = []
    blocks = split_variants(options_raw)
    usage_block = None
    for block in blocks:
        labels = [item["label"].lower() for item in block["labels"]]
        if any(re.match(r"^[пp]2\b", label) for label in labels) and any(
            re.match(r"^[пp]3\b", label) for label in labels
        ):
            usage_block = block
            break

    if usage_block is None:
        notes.append("missing usage options")
        return None, notes

    p3_candidates = []
    for item in usage_block["labels"]:
        label_lower = item["label"].lower()
        if re.match(r"^[пp]3\b", label_lower):
            p3_candidates.append(item)

    exact_p3 = next(
        (
            item
            for item in p3_candidates
            if re.sub(r"\s+", "", item["label"].lower()) in {"п3", "p3"}
        ),
        None,
    )
    chosen = exact_p3 or (p3_candidates[0] if p3_candidates else None)
    if chosen is None or chosen["price"] is None:
        notes.append("missing plain P3 modifier")
        return None, notes

    modifier = float(chosen["price"]) - float(price_p2)
    return modifier, notes


def infer_platforms(title_ru: str, options_raw: Optional[str]) -> tuple[bool, bool]:
    blocks = split_variants(options_raw)
    for block in blocks:
        labels = [item["label"].lower() for item in block["labels"]]
        has_ps4 = any("ps4" in label or "playstation 4" in label for label in labels)
        has_ps5 = any("ps5" in label or "playstation 5" in label for label in labels)
        if has_ps4 or has_ps5:
            return has_ps4, has_ps5

    title_lower = title_ru.lower()
    has_ps4 = "ps4" in title_lower or "playstation 4" in title_lower
    has_ps5 = "ps5" in title_lower or "playstation 5" in title_lower
    if not has_ps4 and not has_ps5:
        return True, True
    return has_ps4, has_ps5


def guess_extension_from_url(url: str) -> str:
    suffix = Path(url.split("?")[0]).suffix.lower()
    if suffix in {".jpg", ".jpeg", ".png", ".webp"}:
        return suffix
    return ".png"


def normalize_yandex_public_key(link: str) -> Optional[str]:
    if not link:
        return None
    link = link.strip().strip('"')
    if not link.lower().startswith("http"):
        link = f"https://{link}"
    parsed = urllib.parse.urlparse(link)
    host = parsed.netloc.lower()
    if not host.endswith("yandex.ru"):
        return None
    path_parts = [part for part in parsed.path.split("/") if part]
    if len(path_parts) < 2:
        return None
    prefix = path_parts[0].lower()
    if prefix not in {"d", "i"}:
        return None
    return f"https://disk.yandex.ru/{prefix}/{path_parts[1]}"


def download_yandex_image(image_url: str, dest_path: Path) -> bool:
    public_key = normalize_yandex_public_key(image_url)
    if not public_key:
        return False
    response = requests.get(YANDEX_PUBLIC_API, params={"public_key": public_key}, timeout=30)
    response.raise_for_status()
    href = response.json().get("href")
    if not href:
        return False
    image_response = requests.get(href, timeout=60)
    image_response.raise_for_status()
    if not image_response.headers.get("Content-Type", "").startswith("image/"):
        return False
    dest_path.write_bytes(image_response.content)
    return True


def _png_chunk(tag: bytes, data: bytes) -> bytes:
    return (
        struct.pack(">I", len(data))
        + tag
        + data
        + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    )


def write_solid_png(dest_path: Path, width: int = 600, height: int = 800) -> None:
    row = b"\x00" + bytes((15, 23, 42)) * width
    raw = row * height
    png = b"\x89PNG\r\n\x1a\n"
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png += _png_chunk(b"IHDR", ihdr)
    png += _png_chunk(b"IDAT", zlib.compress(raw, level=9))
    png += _png_chunk(b"IEND", b"")
    dest_path.write_bytes(png)


def create_placeholder_cover(dest_path: Path, title: str) -> None:
    short_title = title[:56].strip() or "PlayStation Game"
    image_url = PLACEHOLDER_URL + urllib.parse.quote(short_title)
    try:
        response = requests.get(image_url, timeout=15)
        response.raise_for_status()
        dest_path.write_bytes(response.content)
    except Exception:
        write_solid_png(dest_path)


def ensure_cover(
    row: SourceRow,
    index: int,
    assets_dir: Path,
) -> tuple[str, List[str]]:
    notes: List[str] = []
    assets_dir.mkdir(parents=True, exist_ok=True)

    if row.image_url:
        filename = f"{index:04d}{guess_extension_from_url(row.image_url)}"
        dest_path = assets_dir / filename
        try:
            download_yandex_image(row.image_url, dest_path)
            return str(dest_path.resolve()), notes
        except Exception:
            notes.append("cover download failed, placeholder generated")

    placeholder_path = assets_dir / f"{index:04d}_placeholder.png"
    create_placeholder_cover(placeholder_path, row.title_ru)
    notes.append("placeholder cover generated")
    return str(placeholder_path.resolve()), notes


def format_price(value: Optional[float]) -> Optional[float]:
    if value is None:
        return None
    rounded = round(value, 2)
    if math.isclose(rounded, round(rounded)):
        return int(round(rounded))
    return rounded


def build_output_rows(
    source_rows: List[SourceRow],
    fallback_rows: List[SourceRow],
    assets_dir: Path,
    cover_workers: int,
) -> List[PreparedRow]:
    fallback_by_option_ids, fallback_by_title = build_fallback_indexes(source_rows + fallback_rows)
    prepared_rows: List[PreparedRow] = []

    components = build_components(source_rows)
    enriched_components: List[tuple[SourceRow, List[str], List[SourceRow]]] = []
    for component in components:
        enriched_row, notes = enrich_component_row(component, fallback_by_option_ids, fallback_by_title)
        if is_service_row(enriched_row):
            continue
        enriched_components.append((enriched_row, notes, component))

    enriched_components.sort(key=lambda item: item[0].row_number)
    cover_results: Dict[int, tuple[str, List[str]]] = {}
    with ThreadPoolExecutor(max_workers=max(1, cover_workers)) as executor:
        future_map = {
            executor.submit(ensure_cover, row, index, assets_dir): index
            for index, (row, _, _) in enumerate(enriched_components, start=1)
        }
        for future in as_completed(future_map):
            index = future_map[future]
            cover_results[index] = future.result()

    for index, (row, component_notes, component) in enumerate(enriched_components, start=1):
        modifier, modifier_notes = infer_usage_modifier(row.price_p2, row.options_raw)
        has_ps4, has_ps5 = infer_platforms(row.title_ru, row.options_raw)
        cover_path, cover_notes = cover_results[index]

        notes = component_notes + modifier_notes + cover_notes
        if modifier is not None and modifier < 0:
            notes.append("negative P3 modifier, check manually")
        if len(component) > 1:
            notes.append(f"merged duplicate rows: {', '.join(str(item.row_number) for item in component)}")

        prepared_rows.append(
            PreparedRow(
                sort_row_number=row.row_number,
                title_ru=row.title_ru,
                description_ru=DESCRIPTION_RU,
                cover_ru=cover_path,
                cover_en=cover_path,
                title_en=row.title_en,
                description_en=DESCRIPTION_EN,
                price_p2=format_price(row.price_p2) or row.price_p2,
                param1_title_ru=PARAM1_TITLE_RU,
                param1_variant1_ru=PARAM1_VARIANT1_RU,
                param1_variant2_ru=PARAM1_VARIANT2_RU,
                param1_modifier_price=format_price(modifier),
                param1_title_en=PARAM1_TITLE_EN,
                param1_variant1_en=PARAM1_VARIANT1_EN,
                param1_variant2_en=PARAM1_VARIANT2_EN,
                param2_title_ru=PARAM2_TITLE_RU,
                param2_variant1_ru=PLATFORM_PS4_RU if has_ps4 else "",
                param2_variant2_ru=PLATFORM_PS5_RU if has_ps5 else "",
                param2_title_en=PARAM2_TITLE_EN,
                param2_variant1_en=PLATFORM_PS4_EN if has_ps4 else "",
                param2_variant2_en=PLATFORM_PS5_EN if has_ps5 else "",
                instruction_ru=INSTRUCTION_RU,
                instruction_en=INSTRUCTION_EN,
                note="; ".join(dict.fromkeys(notes)),
                source_rows=", ".join(str(item.row_number) for item in sorted(component, key=lambda item: item.row_number)),
            )
        )

    return prepared_rows


def write_workbook(rows: List[PreparedRow], output_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "GGSel"

    headers = [
        "Название товара RU",
        "Описание товара RU",
        "Обложка RU",
        "Обложка EN",
        "Название товара EN",
        "Описание товара EN",
        "Цена товара (П2)",
        "Параметр 1: заголовок RU",
        "Параметр 1: вариант 1 RU",
        "Параметр 1: вариант 2 RU",
        "Параметр 1: модификатор цены",
        "Параметр 1: заголовок EN",
        "Параметр 1: вариант 1 EN",
        "Параметр 1: вариант 2 EN",
        "Параметр 2: заголовок RU",
        "Параметр 2: вариант 1 RU",
        "Параметр 2: вариант 2 RU",
        "Параметр 2: заголовок EN",
        "Параметр 2: вариант 1 EN",
        "Параметр 2: вариант 2 EN",
        "Инструкция RU",
        "Инструкция EN",
        "Примечание",
        "Исходные строки",
    ]
    worksheet.append(headers)

    for row in rows:
        worksheet.append(
            [
                row.title_ru,
                row.description_ru,
                row.cover_ru,
                row.cover_en,
                row.title_en,
                row.description_en,
                row.price_p2,
                row.param1_title_ru,
                row.param1_variant1_ru,
                row.param1_variant2_ru,
                row.param1_modifier_price,
                row.param1_title_en,
                row.param1_variant1_en,
                row.param1_variant2_en,
                row.param2_title_ru,
                row.param2_variant1_ru,
                row.param2_variant2_ru,
                row.param2_title_en,
                row.param2_variant1_en,
                row.param2_variant2_en,
                row.instruction_ru,
                row.instruction_en,
                row.note,
                row.source_rows,
            ]
        )

    info_sheet = workbook.create_sheet("README")
    info_sheet["A1"] = "Как использовать"
    info_sheet["A2"] = (
        "Откройте лист GGSel. Каждая строка соответствует одному товару без дублей. "
        "Колонки идут в порядке ручного заполнения формы. Пути к обложкам указывают на "
        "локальные файлы в папке ggsel_manual_assets/covers."
    )
    info_sheet["A4"] = "Статистика"
    info_sheet["A5"] = f"Товаров в итоговой таблице: {len(rows)}"
    info_sheet["A6"] = (
        "Примечание: если в колонке 'Примечание' указано 'placeholder cover generated', "
        "'missing usage options' или 'negative P3 modifier, check manually', "
        "проверьте эту позицию вручную перед публикацией."
    )
    info_sheet.column_dimensions["A"].width = 120
    info_sheet["A1"].font = Font(bold=True)
    info_sheet["A4"].font = Font(bold=True)
    info_sheet["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    info_sheet["A6"].alignment = Alignment(wrap_text=True, vertical="top")

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(color="FFFFFF", bold=True)
    warning_fill = PatternFill("solid", fgColor="FEF3C7")
    warning_markers = (
        "placeholder cover generated",
        "missing usage options",
        "negative P3 modifier, check manually",
    )

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    worksheet.freeze_panes = "A2"

    widths = {
        1: 38,
        2: 70,
        3: 48,
        4: 48,
        5: 38,
        6: 70,
        7: 16,
        8: 26,
        9: 32,
        10: 32,
        11: 20,
        12: 26,
        13: 32,
        14: 32,
        15: 22,
        16: 20,
        17: 20,
        18: 22,
        19: 20,
        20: 20,
        21: 56,
        22: 56,
        23: 46,
        24: 18,
    }

    for index, width in widths.items():
        worksheet.column_dimensions[get_column_letter(index)].width = width

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        note = str(row[22].value or "")
        if any(marker in note for marker in warning_markers):
            for cell in row:
                cell.fill = warning_fill

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def main() -> None:
    args = parse_args()
    source_rows = load_rows_from_workbook(args.input)

    fallback_rows: List[SourceRow] = []
    for fallback_path in FALLBACK_WORKBOOKS:
        if fallback_path.exists():
            fallback_rows.extend(load_rows_from_workbook(fallback_path))

    output_rows = build_output_rows(
        source_rows,
        fallback_rows,
        args.assets_dir,
        args.cover_workers,
    )
    write_workbook(output_rows, args.output)

    unresolved_modifier = sum(1 for row in output_rows if row.param1_modifier_price is None)
    placeholder_covers = sum(1 for row in output_rows if "placeholder cover generated" in row.note)
    negative_modifiers = sum(1 for row in output_rows if "negative P3 modifier, check manually" in row.note)

    print(f"Workbook created: {args.output.resolve()}")
    print(f"Rows exported: {len(output_rows)}")
    print(f"Rows with placeholder covers: {placeholder_covers}")
    print(f"Rows with missing P3 modifier: {unresolved_modifier}")
    print(f"Rows with negative P3 modifier: {negative_modifiers}")


if __name__ == "__main__":
    main()
