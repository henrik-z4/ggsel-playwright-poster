#!/usr/bin/env python3
from __future__ import annotations

import math
import re
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SOURCE_WORKBOOK = Path("ggsel_manual_upload.xlsx")
OUTPUT_WORKBOOK = Path("ggsel_automation_upload.xlsx")

BASE_DESCRIPTION_RU = """🎮 Премиальный доступ к играм для PlayStation
Более 1000+ игр в наличии с быстрым получением, понятными инструкциями и сопровождением на каждом этапе.
Мы делаем процесс покупки максимально удобным: без лишней суеты, с аккуратной выдачей данных и поддержкой до полного запуска игры.

✨ Почему выбирают нас:
• более 1000 игр в наличии
• быстрая выдача
• подробные инструкции под ваш формат доступа
• сопровождение продавца до установки и запуска
• вежливый сервис и внимательное отношение к каждому заказу

📦 Форматы доступа:
Внимание! В обоих вариантах игра Ваша навсегда!

🔹 П2 — выгодный вариант для быстрого старта
Игра запускается с выданного профиля. Это отличный выбор, если вам важна минимальная цена и возможность начать играть как можно быстрее.

Особенности П2:
• игра запускается с предоставленного аккаунта
• требуется стабильное подключение к интернету
• возможны вылеты
• вариант подходит тем, кто хочет получить игру максимально выгодно

П2 — это прежде всего экономия, но с определенными особенностями использования, которые важно учитывать заранее.

🔹 П3 — максимальный комфорт и стабильность
Игра активируется на вашем личном профиле. Это самый удобный и премиальный вариант использования.

Преимущества П3:
• игра остается на вашем аккаунте
• весь прогресс, сохранения и трофеи идут на ваш личный профиль
• можно играть в привычном режиме
• формат гораздо удобнее для долгого и комфортного использования
• не требует тех ограничений, которые характерны для П2

П3 — лучший выбор для тех, кто ценит удобство, спокойствие и полноценный игровой опыт.

⚡ Что вы получаете после оплаты:
• данные аккаунта
• подробную инструкцию под вашу консоль
• инструкцию именно под выбранный формат доступа
• полное сопровождение продавца до момента установки игры

⏱ Скорость выдачи:
Обычно выдача занимает от 5 минут.
В периоды повышенного спроса срок может составлять до 3 часов.
Мы работаем ежедневно с 09:00 до 23:00 по МСК и всегда стараемся выдать заказ как можно быстрее.

📌 Правила покупки:
• изменять данные выданного аккаунта любым способом строго запрещено
• после успешного оказания услуги возврат не предусмотрен
• совершая покупку, вы автоматически подтверждаете согласие с описанием товара и правилами продажи

💎 Премиальный сервис, большой выбор, быстрая выдача и более 1000 игр в наличии
Выбирайте подходящий формат доступа и начинайте играть без лишних ожиданий."""

BASE_DESCRIPTION_EN = """🎮 Premium PlayStation game access FOREVER
Choose from 1000+ games available with fast delivery, clear instructions, and attentive support at every stage.
We make the whole process smooth and convenient: quick account delivery, detailed guidance, and full seller assistance until your game is installed and ready to launch.

✨ Why customers choose us:
• 1000+ games available
• fast delivery
• detailed instructions for your console and access format
• full support until installation
• premium service and careful assistance with every order

📦 Access formats:
Attention! In both formats the game is yours FOREVER

🔹 P2 — best value for a fast start
The game is played on the provided profile. This is the ideal option if you want the lowest price and quick access.

P2 features:
• the game runs on the provided account
• stable internet connection is required
• disconnects / access interruptions may occasionally happen
• this option is best for buyers who want the most affordable price

P2 is mainly about saving money, while understanding the usage specifics in advance.

🔹 P3 — maximum comfort and stability
The game is activated on your personal profile. This is the most comfortable and premium option.

P3 advantages:
• the game stays on your account
• all progress, saves, and trophies remain on your personal profile
• you can play in a much more familiar and convenient way
• better suited for long-term, comfortable use
• does not come with the same limitations that may apply to P2

P3 is the best choice for buyers who value comfort, stability, and a full premium experience.

⚡ After payment you receive:
• account credentials
• detailed instructions for your console
• specific instructions for your chosen access format
• full seller support until the game is installed

⏱ Delivery time:
Delivery usually takes from 5 minutes.
During peak demand, it may take up to 3 hours.
Support is available daily from 09:00 to 23:00 MSK, and we always aim to deliver as quickly as possible.

📌 Purchase rules:
• changing the provided account credentials in any way is strictly forbidden
• no refunds are available after the service has been successfully delivered
• by completing the purchase, you automatically confirm that you agree with the product description and the sale rules

💎 Premium service, wide selection, fast delivery, and 1000+ games available
Choose the access format that suits you best and start playing without unnecessary delays."""

INSTRUCTION_RU = """Спасибо за покупку!

В ближайшее время с Вами свяжется продавец, выдаст данные аккаунта, инструкцию именно под вашу консоль и выбранный формат доступа, а также Вы получите полное сопровождение продавца до момента установки игры."""

INSTRUCTION_EN = """Thank you for your purchase!

The seller will contact you shortly to provide your account information, instructions specific to your console and selected access format, and you will receive full support from the seller until the game installation."""

REVIEW_MARKERS = (
    "placeholder cover generated",
    "missing usage options",
    "negative P3 modifier, check manually",
)


def cleaned_title(value: str) -> str:
    text = value.strip()
    text = re.sub(r"^👾\s*", "", text)
    return text


def category_primary(title: str) -> str:
    text = cleaned_title(title)
    text = re.sub(r"\s*\((PS4|PS5|PS4/PS5)\)\s*$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+PS4/PS5\s*$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+PS5\s*$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+PS4\s*$", "", text, flags=re.IGNORECASE)
    return re.sub(r"\s{2,}", " ", text).strip()


def category_secondary(primary: str) -> str:
    text = primary
    suffix_patterns = [
        r"\s+Deluxe Edition$",
        r"\s+Deluxe$",
        r"\s+Ultimate Edition$",
        r"\s+Ultimate$",
        r"\s+Complete Edition$",
        r"\s+Complete$",
        r"\s+Definitive Edition$",
        r"\s+Gold Edition$",
        r"\s+Gold$",
        r"\s+Premium Edition$",
        r"\s+Anniversary Edition$",
        r"\s+Phantom$",
    ]
    for pattern in suffix_patterns:
        updated = re.sub(pattern, "", text, flags=re.IGNORECASE).strip()
        if updated != text:
            return updated
    return text


def corrected_modifier(p2_price: float) -> int:
    return max(400, math.ceil(p2_price / 100) * 100)


def joined_description(title: str, base: str) -> str:
    return f"{title}\n\n{base}"


def status_from_note(note: str, p2_price: float) -> str:
    if p2_price > 1990:
        return "review_price"
    if any(marker in note for marker in REVIEW_MARKERS):
        return "review"
    return "ready"


def main() -> None:
    source = load_workbook(SOURCE_WORKBOOK, data_only=True)["GGSel"]

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Automation"
    headers = [
        "Статус",
        "Название RU для публикации",
        "Название EN для публикации",
        "Поиск категории: primary",
        "Поиск категории: secondary",
        "Описание RU",
        "Описание EN",
        "Обложка",
        "Цена П2",
        "Модификатор П3",
        "Цена П3",
        "Платформа PS4",
        "Платформа PS5",
        "Инструкция RU",
        "Инструкция EN",
        "Примечание",
        "Исходные строки",
    ]
    sheet.append(headers)

    for row_idx in range(2, source.max_row + 1):
        title_ru = cleaned_title(str(source.cell(row_idx, 1).value or ""))
        title_en = cleaned_title(str(source.cell(row_idx, 5).value or ""))
        note = str(source.cell(row_idx, 23).value or "")
        p2 = source.cell(row_idx, 7).value
        if not isinstance(p2, (int, float)):
            continue

        publish_ru = f"👾 {title_ru} П2 П3"
        publish_en = f"👾 {title_en} P2 P3"
        primary = category_primary(title_ru)
        secondary = category_secondary(primary)
        mod = corrected_modifier(float(p2))
        p3 = int(p2) + mod
        status = status_from_note(note, float(p2))

        sheet.append(
            [
                status,
                publish_ru,
                publish_en,
                primary,
                secondary,
                joined_description(publish_ru, BASE_DESCRIPTION_RU),
                joined_description(publish_en, BASE_DESCRIPTION_EN),
                source.cell(row_idx, 3).value,
                int(p2) if float(p2).is_integer() else p2,
                mod,
                p3,
                "yes" if source.cell(row_idx, 16).value else "",
                "yes" if source.cell(row_idx, 17).value else "",
                INSTRUCTION_RU,
                INSTRUCTION_EN,
                note,
                source.cell(row_idx, 24).value,
            ]
        )

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(color="FFFFFF", bold=True)
    review_fill = PatternFill("solid", fgColor="FEF3C7")

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    widths = {
        1: 14,
        2: 42,
        3: 42,
        4: 32,
        5: 32,
        6: 72,
        7: 72,
        8: 46,
        9: 12,
        10: 14,
        11: 12,
        12: 12,
        13: 12,
        14: 56,
        15: 56,
        16: 48,
        17: 18,
    }
    for index, width in widths.items():
        sheet.column_dimensions[get_column_letter(index)].width = width

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if row[0].value != "ready":
            for cell in row:
                cell.fill = review_fill

    sheet.freeze_panes = "A2"
    workbook.save(OUTPUT_WORKBOOK)
    print(f"Automation workbook created: {OUTPUT_WORKBOOK.resolve()}")


if __name__ == "__main__":
    main()
