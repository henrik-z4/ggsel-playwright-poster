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
- `scripts/ggsel_build_category_map.py` — сначала собрать карту категорий, чтобы потом постинг шел почти на полном автомате
- `scripts/ggsel_seed_progress_from_live_offers.py` — посеять progress из уже опубликованных товаров в кабинете
- `scripts/mac_text_expander.py` — автозамена для macOS
- `.ggsel_category_map.json` — готовая карта `название игры -> категория GGSel`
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

## карта категорий

самое душное место в GGSel — категория. теперь это вынесено в отдельную карту:

- `.ggsel_category_map.json`

там лежит соответствие нормализованного названия игры и пути категории `Игры -> [игра] -> Аккаунты -> PlayStation`.

если игра уже есть в карте, `ggsel_playwright_poster.py` подставляет категорию сам. если игры нет, можно сначала прогнать `ggsel_build_category_map.py`: он откроет форму, даст выбрать категорию руками и сохранит выбор в карту. после этого основной постер сможет добить товары автоматически.

## основные файлы во время работы

- прогресс: `.ggsel_progress_live_test.jsonl`
- карта категорий: `.ggsel_category_map.json`
- ручная очередь: `.ggsel_manual_needed.xlsx`
- товары без категории: `.ggsel_without_category.xlsx`
- скриншоты ошибок: `.ggsel_runtime/failures/`
- csv параметров: `.ggsel_runtime/params/`

## сначала собрать progress из живого магазина

если часть товаров уже опубликована, сначала лучше посеять progress из кабинета. тогда скрипт не полезет второй раз в уже созданные товары:

```bash
./.venv/bin/python -u scripts/ggsel_seed_progress_from_live_offers.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --output .ggsel_progress_seeded_from_live.jsonl \
  --report .ggsel_live_offer_titles.json
```

если профиль не авторизован, сначала один раз запусти основной скрипт без `--headless` и войди в кабинет.

## сначала набить карту категорий

этот этап ничего не публикует. он только помогает пройти все проблемные категории заранее:

```bash
./.venv/bin/python -u scripts/ggsel_build_category_map.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --publish-progress .ggsel_progress_seeded_from_live.jsonl \
  --map-progress .ggsel_category_map_progress.jsonl \
  --category-map .ggsel_category_map.json \
  --no-category-output .ggsel_without_category.xlsx \
  --start-after-title '' \
  --include-review
```

когда скрипт остановился на категории:

- `Enter` / `c` — категория выбрана, сохранить в карту
- `s` — такой категории нет, отправить товар в `.ggsel_without_category.xlsx`
- `q` — остановить прогон

## потом запустить полный автомат

пример продолжения после уже опубликованного товара:

```bash
./.venv/bin/python -u scripts/ggsel_playwright_poster.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --progress-file .ggsel_progress_seeded_from_live.jsonl \
  --manual-output .ggsel_manual_needed.xlsx \
  --no-category-output .ggsel_without_category.xlsx \
  --category-map .ggsel_category_map.json \
  --param-dir .ggsel_runtime/params \
  --screenshot-dir .ggsel_runtime/failures \
  --start-after-title '' \
  --include-review \
  --category-mode auto \
  --headless
```

для осторожной проверки сначала можно ограничить батч:

```bash
./.venv/bin/python -u scripts/ggsel_playwright_poster.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --progress-file .ggsel_progress_seeded_from_live.jsonl \
  --manual-output .ggsel_manual_needed.xlsx \
  --no-category-output .ggsel_without_category.xlsx \
  --category-map .ggsel_category_map.json \
  --param-dir .ggsel_runtime/params \
  --screenshot-dir .ggsel_runtime/failures \
  --start-after-title '' \
  --include-review \
  --category-mode auto \
  --limit 5 \
  --headless
```

если профиль не авторизован, один раз запусти без `--headless`, войди в кабинет и дальше уже гоняй headless.

## полезные флаги

- `--dry-run` — пройти весь мастер и остановиться перед публикацией
- `--limit N` — взять только первые `N` строк очереди
- `--include-review` — брать еще и строки со статусами `review` / `review_price`
- `--start-after-title '...'` — продолжить после конкретного товара
- `--category-mode auto` — брать категорию из карты или искать через API
- `--category-mode manual` — остановиться на выборе категории и ждать тебя в терминале
- `--category-map file.json` — файл с картой категорий
- `--manual-output file.xlsx` — куда складывать проблемные товары для ручной публикации
- `--no-category-output file.xlsx` — куда складывать товары, для которых категории нет на площадке

## логика очереди

скрипт:
- пропускает уже созданные товары из progress-файла
- пропускает товары без нужной категории
- пишет `created`, `skipped` или `error`

`skipped` и `error` автоматически выгружаются в отдельный excel, чтобы потом не сидеть и не вспоминать, где именно все пошло по жопе.

## если что-то сломалось

смотри сюда:
- `.ggsel_progress_live_test.jsonl`
- `.ggsel_progress_seeded_from_live.jsonl`
- `.ggsel_category_map.json`
- `.ggsel_manual_needed.xlsx`
- `.ggsel_without_category.xlsx`
- `.ggsel_runtime/failures/`

обычно проблема одна из трех:
- GGSel затупил и не дорисовал шаг мастера
- отвалилась нужная категория
- браузерный профиль не авторизован

## дисклеймер

скрипт завязан на текущую верстку GGSel. если они опять перекроят кабинет, какие-то селекторы придется поправить.
