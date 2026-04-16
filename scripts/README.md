# Вспомогательные скрипты

Этот каталог содержит вспомогательные скрипты для настройки и конфигурации проекта Digiseller Poster.

## Скрипты

### `generate_api_key.py`
**Назначение**: Генерирует или проверяет рабочий `api_key` Digiseller.

**Быстрый старт**:
```bash
cd scripts
python generate_api_key.py          # обновить api_key
python generate_api_key.py --check  # проверить актуальность текущего ключа
```

**Требования**:
- Заполненный `../config.json` с `seller_id` и `token`
- Интернет-соединение

**Особенности**:
- Использует общий клиент `digiseller.api` для авторизации и обработки ошибок
- При успешной авторизации автоматически сохраняет `api_key` в `config.json`
- В режиме `--check` выполняет тестовый вызов `/api/seller-goods`

---
### `mac_text_expander.py`
**Назначение**: Глобальная автозамена текстовых шорткатов в macOS для ручного постинга на GGSel.

**Быстрый старт**:
```bash
cd scripts
python -m pip install -r ../requirements.txt
python mac_text_expander.py
```

**Что делает**:
- слушает ввод с клавиатуры глобально
- ждет ввод шортката и `Space`
- удаляет шорткат и вставляет готовый текст через буфер обмена
- поддерживает многострочные RU/EN описания, параметры и инструкции

**Важные условия**:
- macOS должна выдать права `Accessibility` и `Input Monitoring`
- скрипт нужно держать запущенным в фоне, пока вы вручную создаете товары

**Доступные шорткаты**:
- `оп` → описание RU
- `des` → описание EN
- `вар` / `var`
- `п2` / `п3`
- `p2` / `p3`
- `пл` / `pl`
- `ps4` / `ps5`
- `инс` / `ins`

---
### `build_ggsel_quick_sheet.py`
**Назначение**: Делает упрощенную Excel-таблицу для ручного постинга, где остаются только названия и цены.

**Быстрый старт**:
```bash
cd scripts
python build_ggsel_quick_sheet.py
```

**Что делает**:
- берет данные из `../ggsel_manual_upload.xlsx`
- создает `../ggsel_quick_upload.xlsx`
- добавляет `👾` в начало RU/EN названий
- оставляет только название, цену П2, модификатор П3, примечание и исходные строки

---
### `ggsel_playwright_poster.py`
**Назначение**: Боевой Playwright-скрипт для массового добавления товаров в GGSel через браузер.

**Быстрый старт**:
```bash
cd /Users/henrik/Documents/Coding/digiseller_parser_v2
./.venv/bin/python -m pip install -r requirements.txt
./.venv/bin/python -m playwright install chromium
./.venv/bin/python scripts/ggsel_playwright_poster.py
```

**Что делает**:
- открывает `seller.ggsel.com` в persistent browser profile
- ждет ручной логин, если профиль еще не авторизован
- берет строки из `../ggsel_automation_upload.xlsx`
- стартует после `👾 Disney Dreamlight Valley PS4/PS5 П2 П3`
- создает товар через мастер `Основные данные -> Установка цены -> Настройка выдачи`
- ищет категорию только по пути `Игры -> [название] -> Аккаунты -> PlayStation`
- если такой ветки нет, пропускает товар
- использует CSV-импорт параметров вместо ручного создания вариантов
- пишет прогресс в `../.ggsel_progress.jsonl`

**Полезные опции**:
- `--dry-run` — заполнить форму и остановиться перед публикацией
- `--include-review` — брать строки со статусами `review` / `review_price`
- `--limit 10` — обработать только первые 10 строк очереди
- `--start-after-title ""` — начать с самого начала без пропуска первых товаров

---

### `export_goods.py`
**Назначение**: Выгружает каталог товаров продавца в JSON-снимок.

**Быстрый старт**:
```bash
cd scripts
python export_goods.py --rows 200 --pretty
```

**Опции**:
- `--rows` — количество товаров на страницу (по умолчанию 100, максимум 1000)
- `--max-pages` — ограничение на число страниц для выборки
- `--output` — путь к результирующему файлу (по умолчанию `seller-goods-<timestamp>.snapshot.json`)
- `--pretty` — форматированный JSON для ручного анализа

**Что делает**:
- Вызывает `POST /api/seller-goods` с активным `api_key`
- Склеивает все страницы и добавляет таймстамп `fetched_at`
- Сохраняет файл в корень репозитория (игнорируется Git’ом)

## Порядок запуска

1. Сгенерируйте или обновите `api_key`: `python generate_api_key.py`
2. Выгрузите список товаров для базового отчёта: `python export_goods.py --pretty`
3. Выгрузите дерево категорий: `python export_categories.py --pretty`
4. Выгрузите детали товаров: `python export_product_details.py ../seller-goods-<timestamp>.snapshot.json --pretty --max-products 10`

## Примечания

- Все скрипты подразумевают запуск из каталога `scripts/`
- Файл `../config.json` не должен попадать в репозиторий; используйте шаблон `config-template.json`
- Снимки и экспортные файлы игнорируются Git’ом (см. `.gitignore`)

---
### `export_categories.py`
**Назначение**: Выгружает дерево категорий продавца в JSON-снимок.

**Быстрый старт**:
```bash
cd scripts
python export_categories.py --pretty
```

**Опции**:
- `--category-id` — ID категории для выборки (0 для всех категорий, по умолчанию 0)
- `--lang` — язык названий категорий (`ru-RU` или `en-US`, по умолчанию `ru-RU`)
- `--output` — путь к результирующему файлу (по умолчанию `categories-<timestamp>.snapshot.json`)
- `--pretty` — форматированный JSON для ручного анализа

**Что делает**:
- Вызывает `GET /api/categories` с `seller_id`
- Добавляет метаданные `fetched_at` и `query_params`
- Сохраняет файл в корень репозитория (игнорируется Git'ом)

---

### `export_product_details.py`
**Назначение**: Выгружает детальную информацию и параметры для каждого товара из снимка `seller-goods`.

**Быстрый старт**:
```bash
cd scripts
# Сначала выгрузите список товаров
python export_goods.py --pretty
# Затем выгрузите детали для всех товаров
python export_product_details.py ../seller-goods-<timestamp>.snapshot.json --pretty
```

**Опции**:
- `goods_snapshot` — путь к файлу со снимком товаров (обязательный)
- `--output-dir` — директория для хранения детальных снимков (по умолчанию `product-details/`)
- `--max-products` — ограничение на количество товаров для выборки
- `--currency` — валюта для данных товара (`USD`, `RUB`, `EUR`, `UAH`; по умолчанию `RUB`)
- `--lang` — язык данных товара (`ru-RU` или `en-US`, по умолчанию `ru-RU`)
- `--pretty` — форматированный JSON для ручного анализа

**Что делает**:
- Считывает ID товаров из снимка `seller-goods`
- Для каждого товара вызывает:
  - `GET /api/products/{product_id}/data` — детальная информация о товаре
  - `GET /api/products/options/list/{product_id}` — параметры товара
- Сохраняет каждый ответ в отдельный файл `product-{id}-data.snapshot.json` и `product-{id}-options.snapshot.json`
- Создает директорию `product-details/` (игнорируется Git'ом)

---

### `export_to_excel.py`
**Назначение**: Экспортирует JSON-снимок товаров в многостраничный Excel-файл.

**Быстрый старт**:
```bash
cd scripts
python export_to_excel.py ../seller-goods-20231015.snapshot.json --validate
```

**Опции**:
- `input` — путь к JSON-снимку (обязательный параметр)
- `--output` — путь к результирующему Excel-файлу (по умолчанию `products-<timestamp>.xlsx`)
- `--validate` — проверить данные перед записью (рекомендуется)

**Что делает**:
- Загружает JSON-снимок и нормализует данные через лёгкие модели (`digiseller.export_models`)
- Создаёт многостраничный Excel-файл со следующими листами:
  - Products — основная информация о товарах
  - Categories — категории товаров
  - Options — параметры товаров
  - OptionVariants — варианты параметров
  - Statistics — статистика продаж и отзывов
  - Sellers — информация о продавцах
- Валидирует схему данных и типы колонок (при использовании `--validate`)
- Сохраняет результат в Excel-файл

**Дополнительная документация**: См. `../EXCEL_EXPORT.md` для полного описания колонок и примеров использования.

**Полный workflow**:
```bash
# 1. Сгенерируйте или обновите api_key
python generate_api_key.py

# 2. Выгрузите список товаров
python export_goods.py --rows 200 --pretty --output ../products.snapshot.json

# 3. Экспортируйте данные в Excel с валидацией
python export_to_excel.py ../products.snapshot.json --validate --output ../products.xlsx
```
