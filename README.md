# ggsel playwright poster

скрипт для полуавтоматической массовой заливки товаров в GGSel через браузер.

идея простая:
- берем строки из `ggsel_automation_upload.xlsx`
- ищем только категорию вида `Игры -> [название игры] -> Аккаунты -> PlayStation`
- создаем товар через мастер GGSel
- ставим цену за `П2`
- заливаем параметры `П2/П3` и `PlayStation 4/5` через csv
- добавляем инструкции RU/EN
- публикуем
- если товар не удалось добить автоматически, кидаем его в отдельный excel для ручной доработки

## что лежит в репе

- `scripts/ggsel_playwright_poster.py` — боевой скрипт
- `scripts/build_ggsel_automation_sheet.py` — сборка автоматизационной таблицы
- `scripts/build_ggsel_manual_sheet.py` — сборка полной ручной таблицы
- `scripts/build_ggsel_quick_sheet.py` — короткая таблица для ручной работы
- `scripts/mac_text_expander.py` — автозамена для macOS
- `requirements.txt` — зависимости

## что нужно перед запуском

1. python `3.12+`
2. виртуальное окружение
3. playwright chromium
4. авторизованный профиль GGSel

быстрый старт:

```bash
cd /path/to/repo
python3 -m venv .venv
./.venv/bin/python -m pip install -r requirements.txt
./.venv/bin/python -m playwright install chromium
```

## как это вообще работает

скрипт не пытается тупо тыкать категории в интерфейсе, потому что интерфейс GGSel местами ведет себя как бешеная табуретка.

вместо этого он:
- через внутренний API ищет игру
- проверяет наличие ветки `Аккаунты -> PlayStation`
- напрямую задает найденный путь в react-компонент категории
- заполняет шаги мастера
- сохраняет прогресс в jsonl

если товар не прошел:
- делается скриншот ошибки
- строка попадает в `manual needed` excel

## основные файлы во время работы

- прогресс: `.ggsel_progress_live_test.jsonl`
- ручная очередь: `.ggsel_manual_needed.xlsx`
- скриншоты ошибок: `.ggsel_runtime/failures/`
- csv параметров: `.ggsel_runtime/params/`

## пример запуска

пример продолжения после уже опубликованного товара:

```bash
./.venv/bin/python -u scripts/ggsel_playwright_poster.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --progress-file .ggsel_progress_live_test.jsonl \
  --manual-output .ggsel_manual_needed.xlsx \
  --param-dir .ggsel_runtime/params \
  --screenshot-dir .ggsel_runtime/failures \
  --start-after-title '👾 Sniper Elite VR PS4/PS5 П2 П3' \
  --headless
```

для осторожной проверки сначала можно ограничить батч:

```bash
./.venv/bin/python -u scripts/ggsel_playwright_poster.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --progress-file .ggsel_progress_live_test.jsonl \
  --manual-output .ggsel_manual_needed.xlsx \
  --param-dir .ggsel_runtime/params \
  --screenshot-dir .ggsel_runtime/failures \
  --start-after-title '👾 Sniper Elite VR PS4/PS5 П2 П3' \
  --limit 5 \
  --headless
```

если профиль не авторизован, один раз запусти без `--headless`, войди в кабинет и дальше уже гоняй headless.

## полезные флаги

- `--dry-run` — пройти весь мастер и остановиться перед публикацией
- `--limit N` — взять только первые `N` строк очереди
- `--include-review` — брать еще и строки со статусами `review` / `review_price`
- `--start-after-title '...'` — продолжить после конкретного товара
- `--manual-output file.xlsx` — куда складывать проблемные товары для ручной публикации

## логика очереди

скрипт:
- пропускает уже созданные товары из progress-файла
- пропускает товары без нужной категории
- пишет `created`, `skipped` или `error`

`skipped` и `error` автоматически выгружаются в отдельный excel, чтобы потом не сидеть и не вспоминать, где именно все пошло по жопе.

## если что-то сломалось

смотри сюда:
- `.ggsel_progress_live_test.jsonl`
- `.ggsel_manual_needed.xlsx`
- `.ggsel_runtime/failures/`

обычно проблема одна из трех:
- GGSel затупил и не дорисовал шаг мастера
- отвалилась нужная категория
- браузерный профиль не авторизован

## дисклеймер

скрипт завязан на текущую верстку GGSel. если они опять перекроят кабинет, какие-то селекторы придется поправить.
