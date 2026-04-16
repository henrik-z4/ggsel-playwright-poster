#!/usr/bin/env python3
from __future__ import annotations

import subprocess
import threading
import time
from textwrap import dedent

from pynput import keyboard

REPLACE_DELAY_SECONDS = 0.03
CLIPBOARD_SETTLE_SECONDS = 0.2
POST_REPLACE_COOLDOWN_SECONDS = 0.08


DESCRIPTION_RU = dedent(
    """
    🎮 Премиальный доступ к играм для PlayStation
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
    Выбирайте подходящий формат доступа и начинайте играть без лишних ожиданий.
    """
).strip()

DESCRIPTION_EN = dedent(
    """
    🎮 Premium PlayStation game access FOREVER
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
    Choose the access format that suits you best and start playing without unnecessary delays.
    """
).strip()

EXPANSIONS = {
    "оп": DESCRIPTION_RU,
    "des": DESCRIPTION_EN,
    "вар": "Вариант использования",
    "var": "Usage variation",
    "п2": "П2 (игра на выданном профиле)",
    "п3": "П3 – активация на Ваш личный профиль",
    "p2": "P2 – play on the given profile",
    "p3": "P3 – activation on your own profile",
    "пл": "Платформа",
    "pl": "Platform",
    "ps4": "PlayStation 4",
    "ps5": "PlayStation 5",
    "инс": (
        "Спасибо за покупку!\n\n"
        "В ближайшее время с Вами свяжется продавец, выдаст данные аккаунта, "
        "инструкцию именно под вашу консоль и выбранный формат доступа, а также "
        "Вы получите полное сопровождение продавца до момента установки игры."
    ),
    "ins": (
        "Thank you for your purchase!\n\n"
        "The seller will contact you shortly to provide your account information, "
        "instructions specific to your console and selected access format, and you "
        "will receive full support from the seller until the game installation."
    ),
}


class TextExpander:
    def __init__(self, expansions: dict[str, str]) -> None:
        self.expansions = expansions
        self.buffer = ""
        self.max_shortcut_len = max(len(shortcut) for shortcut in expansions)
        self.suspended = False
        self.lock = threading.Lock()

    def run(self) -> None:
        print("Text expander started.")
        print("Shortcuts:", ", ".join(sorted(self.expansions)))
        print("Press Ctrl+C in Terminal to stop.")
        print("Grant Accessibility and Input Monitoring permissions if macOS asks.")
        with keyboard.Listener(on_press=self.on_press) as listener:
            listener.join()

    def on_press(self, key: keyboard.Key | keyboard.KeyCode) -> None:
        with self.lock:
            if self.suspended:
                return

            if key == keyboard.Key.space:
                shortcut = self.buffer
                expansion = self.expansions.get(shortcut)
                self.buffer = ""
                if expansion is not None:
                    self.suspended = True
                    threading.Thread(
                        target=self.replace_shortcut,
                        args=(shortcut, expansion),
                        daemon=True,
                    ).start()
                return

            if key == keyboard.Key.backspace:
                self.buffer = self.buffer[:-1]
                return

            if key in (
                keyboard.Key.enter,
                keyboard.Key.tab,
                keyboard.Key.esc,
                keyboard.Key.delete,
                keyboard.Key.left,
                keyboard.Key.right,
                keyboard.Key.up,
                keyboard.Key.down,
                keyboard.Key.home,
                keyboard.Key.end,
                keyboard.Key.page_up,
                keyboard.Key.page_down,
            ):
                self.buffer = ""
                return

            if isinstance(key, keyboard.KeyCode) and key.char:
                if key.char.isprintable():
                    self.buffer = (self.buffer + key.char)[-self.max_shortcut_len :]
                    return

            self.buffer = ""

    def replace_shortcut(self, shortcut: str, expansion: str) -> None:
        try:
            # Let the target field finish processing the actual Space key press.
            time.sleep(REPLACE_DELAY_SECONDS)

            self.send_backspaces(len(shortcut) + 1)

            self.paste_text(expansion)
            self.send_space()
        finally:
            time.sleep(POST_REPLACE_COOLDOWN_SECONDS)
            self.suspended = False

    def send_backspaces(self, count: int) -> None:
        self.run_osascript(
            [
                'tell application "System Events"',
                f"repeat {count} times",
                "key code 51",
                "end repeat",
                "end tell",
            ]
        )

    def send_space(self) -> None:
        self.run_osascript(
            [
                'tell application "System Events"',
                "key code 49",
                "end tell",
            ]
        )

    def paste_clipboard(self) -> None:
        self.run_osascript(
            [
                'tell application "System Events"',
                "key code 9 using command down",
                "end tell",
            ]
        )

    def paste_text(self, text: str) -> None:
        old_clipboard = self.read_clipboard()
        try:
            self.write_clipboard(text)
            time.sleep(CLIPBOARD_SETTLE_SECONDS)
            self.paste_clipboard()
        finally:
            time.sleep(CLIPBOARD_SETTLE_SECONDS)
            self.write_clipboard(old_clipboard)

    @staticmethod
    def read_clipboard() -> str:
        result = subprocess.run(
            ["pbpaste"],
            check=True,
            capture_output=True,
        )
        return result.stdout.decode("utf-8", errors="ignore")

    @staticmethod
    def write_clipboard(text: str) -> None:
        subprocess.run(
            ["pbcopy"],
            input=text.encode("utf-8"),
            check=True,
        )

    @staticmethod
    def run_osascript(lines: list[str]) -> None:
        command = "\n".join(lines)
        subprocess.run(["osascript", "-e", command], check=True)


def main() -> None:
    TextExpander(EXPANSIONS).run()


if __name__ == "__main__":
    main()
