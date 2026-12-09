<p align="center">
  <img src="assets/cover.svg" alt="PriceFlow Engine — Excel, CSV &amp; Google Sheets Automation" width="100%" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10%2B-14532d?style=flat-square&logo=python&logoColor=white" alt="Python 3.10+" />
  <img src="https://img.shields.io/badge/Excel-openpyxl%20(5%20Sheets%20%2B%20Charts)-14532d?style=flat-square" alt="openpyxl" />
  <img src="https://img.shields.io/badge/Google%20Sheets-Apps%20Script%20V8-166534?style=flat-square" alt="Google Apps Script" />
  <img src="https://img.shields.io/badge/Tests-pytest%20%2B%20ruff%20CI-18181b?style=flat-square" alt="CI" />
  <img src="https://img.shields.io/badge/License-MIT-52525b?style=flat-square" alt="MIT License" />
</p>

---

## О проекте

**PriceFlow Engine** — производственный конвейер обработки табличных данных для e-commerce, маркетплейсов и оптовых закупок. Решает типовую боль бизнеса: когда от разных поставщиков ежедневно приходят «грязные» прайсы в Excel и CSV с разными колонками, валютами, дублями и ошибками, а на выходе нужен **единый чистый мастер-каталог с живыми формулами, графиками и контролем аномалий**.

В репозитории две равноценные части:
1. **Python ETL + `openpyxl`** (`src/priceflow/`) — очистка, дедупликация, выбор лучшего поставщика, исторический Diff, детектор ценовых выбросов и сборка 5-листового Excel-отчёта.
2. **Google Sheets + Apps Script** (`google_apps_script/Code.gs`) — готовый скрипт с кастомным меню, загрузкой курсов ЦБ РФ, батч-очисткой, подсветкой аномалий и отправкой сводки в Telegram.

---

## Что происходит с «грязными» данными (ДО → ПОСЛЕ)

| Проблема во входном прайсе | Пример «ДО» | Результат «ПОСЛЕ» | Запись в `Audit_Log` |
| --- | --- | --- | --- |
| Шапка с реквизитами и объединёнными ячейками | Заголовки только в 4-й строке | Автопоиск строки заголовка и маппинг синонимов | — |
| Кириллица в латинском артикуле (гомоглифы) | `АВ-1001` / `СВ-2001` | `AB-1001` / `CB-2001` | `HOMOGLYPH_FIXED` |
| Смешанные валюты и форматы чисел | `$68.50`, `€54,00`, `18 490,00 ₽` | Конвертация в `RUB` (`6 336.25 ₽`, `5 410.80 ₽`) | `CURRENCY_CONVERTED` |
| Дубли артикулов внутри одного поставщика | `АВ-1001` и `ab 1001` | Объединение по стратегии `best_price` / `max_stock` | `DUPLICATE_MERGED` |
| Текстовые и отрицательные остатки | `"в наличии"`, `">25"`, `-3`, `"нет"` | `10`, `25`, `0`, `0` | `INVALID_STOCK` |
| Ошибка поставщика («лишний ноль» в цене) | `129 000 ₽` vs `8 950 ₽` у др. поставщика | Выбран адекватный поставщик + красный флаг `Аномалия` | `PRICE_ANOMALY` |
| Разнобой в телефонах и кодировке CSV | `89991112233` (CP1251, `;`) | `+7 (999) 111-22-33` (UTF-8) | `PHONE_NORMALIZED` |

---

## Результат работы (Dashboard и готовый Excel)

Ниже — реальная сводка, сгенерированная конвейером на демонстрационных данных (`samples/input/`):

<p align="center">
  <img src="assets/dashboard_preview.svg" alt="PriceFlow Dashboard Preview" width="100%" />
</p>

📥 **Готовый сгенерированный отчёт (можно скачать и открыть в Excel):** [samples/output/PriceFlow_Report.xlsx](samples/output/PriceFlow_Report.xlsx)

### Структура 5 листов в `PriceFlow_Report.xlsx`

1. **`Dashboard`** — KPI-сводка на живых формулах (`COUNTA`, `COUNTIF`, `AVERAGE`, `SUMPRODUCT`), аналитика по категориям (`COUNTIF`, `AVERAGEIF`, `SUMIF`) и встроенный нативный график **`BarChart`**.
2. **`Master_Catalog`** — чистый каталог с живыми формулами расчёта розницы (округление `...90 ₽`), маржи (`₽` и `%`), дельты к прошлому дню, автофильтром, закреплённой шапкой и **условным форматированием**.
3. **`Price_Diff`** — журнал всех изменений (`NEW`, `PRICE_UP`, `PRICE_DOWN`, `OUT_OF_STOCK`, `BACK_IN_STOCK`, `REMOVED`).
4. **`Supplier_Compare`** — матрица сравнения цен поставщиков с живыми формулами `=MIN(...)` и расчётом экономии.
5. **`Audit_Log`** — прозрачный журнал всех исправленных строк, дублей, конвертаций и ценовых выбросов.

---

## Архитектура конвейера

```mermaid
flowchart LR
    A["Поставщик А<br/>(Messy .xlsx)"] --> S["Schema Detector<br/>(Header + Synonyms)"]
    B["Поставщик Б<br/>(CP1251 .csv)"] --> S
    S --> C["Cleaner & Dedup<br/>(SKU, FX, Stock, Phone)"]
    C --> R["Reconciler & Diff<br/>(Best Supplier + Anomalies)"]
    P["Previous Catalog"] -.-> R
    R --> X["Excel Builder (openpyxl)<br/>5 Sheets · Formulas · Chart"]
    R --> J["summary.json &<br/>Dashboard SVG"]
    G["Google Sheets<br/>Apps Script (Code.gs)"] --> CBR["ЦБ РФ API +<br/>Telegram Digest"]
```

---

## Быстрый старт (Python CLI)

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e ".[dev]"

# 1. Сгенерировать «грязные» тестовые прайсы
python -m priceflow generate-demo --out-dir samples/input

# 2. Запустить очистку, сверку и сборку Excel-отчёта
python -m priceflow run `
  --supplier "ТехноОпт=samples/input/supplier_a_dirty.xlsx" `
  --supplier "МегаСклад=samples/input/supplier_b_dirty.csv" `
  --previous samples/input/previous_catalog.xlsx `
  --output samples/output/PriceFlow_Report.xlsx `
  --preview-svg assets/dashboard_preview.svg

# 3. Запустить тесты и линтер
ruff check src tests
pytest -v
```

---

## Установка Google Apps Script (для Google Таблиц)

1. Откройте Google Таблицу → **Расширения → Apps Script**.
2. Скопируйте содержимое [`google_apps_script/Code.gs`](google_apps_script/Code.gs) и манифест [`google_apps_script/appsscript.json`](google_apps_script/appsscript.json).
3. Перезагрузите таблицу — в верхнем меню появится пункт **PriceFlow** с 5 командами:
   * Обновление курсов ЦБ РФ (`cbr-xml-daily.ru` + `CacheService`)
   * Батч-очистка прайса (`getValues()` / `setValues()`)
   * Сверка с прошлым каталогом и цветовая подсветка аномалий
   * Отправка HTML-сводки в Telegram (токен и `chat_id` задаются в *Script Properties*)
   * Настройка ежедневного триггера в `08:00`

---

## Лицензия

Распространяется под лицензией [MIT](LICENSE).
