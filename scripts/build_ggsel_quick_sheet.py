#!/usr/bin/env python3
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SOURCE_WORKBOOK = Path("ggsel_manual_upload.xlsx")
OUTPUT_WORKBOOK = Path("ggsel_quick_upload.xlsx")


def prefixed_title(value: str | None) -> str:
    text = (value or "").strip()
    if not text:
        return ""
    if text.startswith("👾"):
        return text
    return f"👾 {text}"


def main() -> None:
    source = load_workbook(SOURCE_WORKBOOK, data_only=True)["GGSel"]

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "QuickUpload"

    headers = [
        "Название товара RU",
        "Название товара EN",
        "Цена товара (П2)",
        "Модификатор цены П3",
        "Примечание",
        "Исходные строки",
    ]
    sheet.append(headers)

    for row_idx in range(2, source.max_row + 1):
        sheet.append(
            [
                prefixed_title(source.cell(row_idx, 1).value),
                prefixed_title(source.cell(row_idx, 5).value),
                source.cell(row_idx, 7).value,
                source.cell(row_idx, 11).value,
                source.cell(row_idx, 23).value,
                source.cell(row_idx, 24).value,
            ]
        )

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    widths = {
        1: 42,
        2: 42,
        3: 18,
        4: 20,
        5: 52,
        6: 18,
    }

    for index, width in widths.items():
        sheet.column_dimensions[get_column_letter(index)].width = width

    sheet.freeze_panes = "A2"

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    workbook.save(OUTPUT_WORKBOOK)
    print(f"Quick workbook created: {OUTPUT_WORKBOOK.resolve()}")


if __name__ == "__main__":
    main()
