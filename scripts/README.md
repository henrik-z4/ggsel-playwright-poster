# scripts

коротко, чтобы не копаться как проклятый.

## главный сценарий

1. `ggsel_seed_progress_from_live_offers.py`

собирает progress из уже опубликованных товаров в кабинете GGSel. нужен, чтобы скрипт не создавал дубли.

2. `ggsel_build_category_map.py`

ничего не публикует. только помогает пройти категории: если категория нашлась сама, пишет ее в `.ggsel_category_map.json`; если не нашлась, дает выбрать руками и тоже сохраняет.

3. `ggsel_playwright_poster.py`

боевой постинг. берет таблицу, progress и category map, потом создает товары через браузер.

## подготовка таблиц

- `build_ggsel_automation_sheet.py` — собрать таблицу под автоматический постинг
- `build_ggsel_manual_sheet.py` — собрать полную таблицу для ручной работы
- `build_ggsel_quick_sheet.py` — собрать короткую таблицу с названиями и ценами

## ручная помощь

- `mac_text_expander.py` — автозамена текста на macOS
- `run_text_expander.command` — запуск expander двойным кликом

## порядок, который обычно нужен

```bash
./.venv/bin/python -u scripts/ggsel_seed_progress_from_live_offers.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --output .ggsel_progress_seeded_from_live.jsonl \
  --report .ggsel_live_offer_titles.json

./.venv/bin/python -u scripts/ggsel_build_category_map.py \
  --input ggsel_automation_upload.xlsx \
  --profile-dir /tmp/ggsel-playwright-profile \
  --publish-progress .ggsel_progress_seeded_from_live.jsonl \
  --map-progress .ggsel_category_map_progress.jsonl \
  --category-map .ggsel_category_map.json \
  --no-category-output .ggsel_without_category.xlsx \
  --start-after-title '' \
  --include-review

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

если логин слетел, запусти без `--headless`, войди в кабинет и продолжай.
