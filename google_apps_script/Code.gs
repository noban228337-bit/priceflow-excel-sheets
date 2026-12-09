/**
 * PriceFlow Engine — Google Sheets Apps Script Automation Suite
 *
 * Возможности:
 * 1. Кастомное меню "PriceFlow" в интерфейсе Google Таблиц
 * 2. Синхронизация актуальных курсов ЦБ РФ (USD / EUR / CNY) с кэшированием
 * 3. Батч-очистка прайса (кириллица в SKU, мультивалютные цены, остатки, телефоны, дубли)
 * 4. Сверка с прошлым каталогом, расчёт дельт и цветовая подсветка ценовых аномалий
 * 5. Отправка HTML-сводки в Telegram Bot API (секреты хранятся в ScriptProperties)
 * 6. Идемпотентная настройка ежедневного триггера в 08:00
 */

const PF_CONFIG = {
  RAW_SHEET: 'Raw_Input',
  MASTER_SHEET: 'Master_Catalog',
  PREV_SHEET: 'Previous_Catalog',
  FX_SHEET: 'FX_Rates',
  AUDIT_SHEET: 'Audit_Log',
  CBR_API_URL: 'https://www.cbr-xml-daily.ru/daily_json.js',
  FX_CACHE_TTL_SEC: 21600, // 6 hours
  ANOMALY_THRESHOLD_PCT: 15.0,
  DEFAULT_MARKUP: 0.35,
};

const CYR_TO_LAT = {
  'А': 'A', 'В': 'B', 'С': 'C', 'Е': 'E', 'К': 'K', 'М': 'M',
  'Н': 'H', 'О': 'O', 'Р': 'P', 'Т': 'T', 'Х': 'X', 'У': 'Y',
};

/**
 * Добавляет меню PriceFlow при открытии таблицы.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('PriceFlow')
    .addItem('1. Обновить курсы ЦБ РФ', 'syncCbrRates')
    .addItem('2. Очистить и нормализовать прайс', 'cleanAndNormalizeSheet')
    .addItem('3. Сверить цены и подсветить аномалии', 'reconcileAndHighlight')
    .addSeparator()
    .addItem('4. Отправить сводку в Telegram', 'sendTelegramSummary')
    .addItem('5. Включить автозапуск (08:00)', 'setupDailyTrigger')
    .addToUi();
}

/**
 * Загружает курсы ЦБ РФ с кэшированием в CacheService и обновляет лист FX_Rates.
 * @return {{RUB: number, USD: number, EUR: number, CNY: number}}
 */
function syncCbrRates() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('PF_CBR_RATES');
  let rates;

  if (cached) {
    rates = JSON.parse(cached);
  } else {
    const resp = UrlFetchApp.fetch(PF_CONFIG.CBR_API_URL, { muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) {
      throw new Error('Ошибка загрузки курсов ЦБ РФ: HTTP ' + resp.getResponseCode());
    }
    const payload = JSON.parse(resp.getContentText());
    const v = payload.Valute || {};
    rates = {
      RUB: 1.0,
      USD: v.USD ? Number((v.USD.Value / v.USD.Nominal).toFixed(4)) : 92.5,
      EUR: v.EUR ? Number((v.EUR.Value / v.EUR.Nominal).toFixed(4)) : 100.2,
      CNY: v.CNY ? Number((v.CNY.Value / v.CNY.Nominal).toFixed(4)) : 12.8,
    };
    cache.put('PF_CBR_RATES', JSON.stringify(rates), PF_CONFIG.FX_CACHE_TTL_SEC);
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = _getOrCreateSheet(ss, PF_CONFIG.FX_SHEET);
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const rows = [
    ['Валюта', 'Курс к RUB', 'Обновлено'],
    ['RUB', rates.RUB, nowStr],
    ['USD', rates.USD, nowStr],
    ['EUR', rates.EUR, nowStr],
    ['CNY', rates.CNY, nowStr],
  ];
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#14532d').setFontColor('#ffffff');
  return rates;
}

/**
 * Батч-очистка прайс-листа (без построчных вызовов Sheets API):
 * нормализует SKU, валюты, остатки, телефоны и объединяет дубли.
 */
function cleanAndNormalizeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(PF_CONFIG.RAW_SHEET);
  if (!rawSheet) {
    throw new Error('Не найден входной лист "' + PF_CONFIG.RAW_SHEET + '".');
  }

  const rates = _loadRatesFromSheet(ss);
  const values = rawSheet.getDataRange().getValues();
  if (values.length < 2) {
    return;
  }

  const bySku = new Map();
  const auditRows = [['Уровень', 'Код', 'Строка', 'SKU', 'Описание']];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const rowNum = i + 1;
    const rawSku = String(row[0] || '').trim();
    const skuRes = _normalizeSku(rawSku);
    if (!skuRes.sku) {
      auditRows.push(['WARN', 'ROW_SKIPPED', rowNum, '—', 'Пустой артикул']);
      continue;
    }
    if (skuRes.fixed) {
      auditRows.push(['INFO', 'HOMOGLYPH_FIXED', rowNum, skuRes.sku, rawSku + ' → ' + skuRes.sku]);
    }

    const name = String(row[1] || '').replace(/\s+/g, ' ').trim() || ('Товар ' + skuRes.sku);
    const category = String(row[2] || 'Прочее').trim();
    const priceRes = _parsePrice(row[3], row[4], rates);
    if (!priceRes.rub) {
      auditRows.push(['ERROR', 'ROW_SKIPPED', rowNum, skuRes.sku, 'Некорректная цена: ' + row[3]]);
      continue;
    }
    if (priceRes.currency !== 'RUB') {
      auditRows.push(['INFO', 'CURRENCY_CONVERTED', rowNum, skuRes.sku, priceRes.orig + ' ' + priceRes.currency + ' → ' + priceRes.rub + ' ₽']);
    }

    const stock = _parseStock(row[5]);
    const phone = _normalizePhone(row[6]);

    const item = {
      sku: skuRes.sku,
      name: name,
      category: category,
      costRub: priceRes.rub,
      stock: stock,
      phone: phone,
      rowNum: rowNum,
    };

    if (bySku.has(skuRes.sku)) {
      const existing = bySku.get(skuRes.sku);
      const existingScore = (existing.stock > 0 ? 0 : 1e9) + existing.costRub;
      const newScore = (item.stock > 0 ? 0 : 1e9) + item.costRub;
      if (newScore < existingScore) {
        bySku.set(skuRes.sku, item);
      }
      auditRows.push(['WARN', 'DUPLICATE_MERGED', rowNum, skuRes.sku, 'Объединён дубль (выбрана лучшая цена в наличии)']);
    } else {
      bySku.set(skuRes.sku, item);
    }
  }

  const masterRows = [[
    'SKU', 'Наименование', 'Категория', 'Закупка (₽)', 'Розница (₽)', 'Маржа %', 'Остаток', 'Телефон',
  ]];
  const sortedSkus = Array.from(bySku.keys()).sort();

  sortedSkus.forEach(function (sku, idx) {
    const it = bySku.get(sku);
    const r = idx + 2;
    masterRows.push([
      it.sku,
      it.name,
      it.category,
      it.costRub,
      '=ROUND(D' + r + '*(1+' + PF_CONFIG.DEFAULT_MARKUP + ')/100,0)*100-10',
      '=IF(E' + r + '>0,(E' + r + '-D' + r + ')/E' + r + ',0)',
      it.stock,
      it.phone,
    ]);
  });

  const masterSheet = _getOrCreateSheet(ss, PF_CONFIG.MASTER_SHEET);
  masterSheet.clear();
  masterSheet.getRange(1, 1, masterRows.length, masterRows[0].length).setValues(masterRows);
  masterSheet.getRange(1, 1, 1, masterRows[0].length)
    .setFontWeight('bold')
    .setBackground('#14532d')
    .setFontColor('#ffffff');
  masterSheet.setFrozenRows(1);

  if (masterRows.length > 1) {
    masterSheet.getRange(2, 4, masterRows.length - 1, 2).setNumberFormat('#,##0 "₽"');
    masterSheet.getRange(2, 6, masterRows.length - 1, 1).setNumberFormat('0.0%');
  }

  const auditSheet = _getOrCreateSheet(ss, PF_CONFIG.AUDIT_SHEET);
  auditSheet.clear();
  auditSheet.getRange(1, 1, auditRows.length, 5).setValues(auditRows);
  auditSheet.getRange(1, 1, 1, 5)
    .setFontWeight('bold')
    .setBackground('#14532d')
    .setFontColor('#ffffff');
  auditSheet.setFrozenRows(1);
}

/**
 * Сверяет Master_Catalog с Previous_Catalog и подсвечивает скачки цен / дефицит.
 */
function reconcileAndHighlight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName(PF_CONFIG.MASTER_SHEET);
  const prev = ss.getSheetByName(PF_CONFIG.PREV_SHEET);
  if (!master || !prev) {
    throw new Error('Требуются листы Master_Catalog и Previous_Catalog.');
  }

  const prevData = prev.getDataRange().getValues();
  const prevMap = new Map();
  for (let i = 1; i < prevData.length; i++) {
    const sku = String(prevData[i][0] || '').trim();
    if (sku) {
      prevMap.set(sku, Number(prevData[i][3] || 0));
    }
  }

  const masterValues = master.getDataRange().getValues();
  if (masterValues.length < 2) {
    return;
  }

  const statusCols = [['Дельта %', 'Статус']];
  const bgColors = [['#14532d', '#14532d']];

  for (let i = 1; i < masterValues.length; i++) {
    const sku = String(masterValues[i][0]);
    const cost = Number(masterValues[i][3] || 0);
    const stock = Number(masterValues[i][6] || 0);
    const oldCost = prevMap.get(sku);

    let delta = 0;
    let status = 'UNCHANGED';
    let color = '#ffffff';

    if (oldCost === undefined) {
      status = 'NEW';
      color = '#dcfce7';
    } else if (stock === 0) {
      status = 'OUT_OF_STOCK';
      color = '#fef3c7';
    } else if (oldCost > 0) {
      delta = (cost - oldCost) / oldCost;
      if (Math.abs(delta * 100) >= PF_CONFIG.ANOMALY_THRESHOLD_PCT) {
        status = 'ANOMALY';
        color = '#fee2e2';
      } else if (delta > 0.005) {
        status = 'PRICE_UP';
        color = '#fef3c7';
      } else if (delta < -0.005) {
        status = 'PRICE_DOWN';
        color = '#dcfce7';
      }
    }

    statusCols.push([delta, status]);
    bgColors.push([color, color]);
  }

  const outRange = master.getRange(1, 9, statusCols.length, 2);
  outRange.setValues(statusCols);
  outRange.setBackgrounds(bgColors);
  master.getRange(1, 9, 1, 2).setFontWeight('bold').setFontColor('#ffffff');
  master.getRange(2, 9, statusCols.length - 1, 1).setNumberFormat('0.0%');
}

/**
 * Отправляет краткую сводку по каталогу в Telegram Bot API.
 * Токен и chat_id задаются в Project Settings -> Script Properties:
 *   TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID
 */
function sendTelegramSummary() {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('TELEGRAM_BOT_TOKEN');
  const chatId = props.getProperty('TELEGRAM_CHAT_ID');
  if (!token || !chatId) {
    throw new Error('Задайте TELEGRAM_BOT_TOKEN и TELEGRAM_CHAT_ID в Script Properties.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName(PF_CONFIG.MASTER_SHEET);
  if (!master) {
    throw new Error('Лист Master_Catalog не найден.');
  }

  const rows = master.getDataRange().getValues().slice(1);
  const total = rows.length;
  const inStock = rows.filter(function (r) { return Number(r[6]) > 0; }).length;
  const anomalies = rows.filter(function (r) { return r[9] === 'ANOMALY'; }).length;

  const text = [
    '<b>PriceFlow — Сводка Google Sheets</b>',
    '• Всего SKU: <b>' + total + '</b>',
    '• В наличии: <b>' + inStock + '</b> (OOS: ' + (total - inStock) + ')',
    '• Ценовых аномалий: <b>' + anomalies + '</b>',
  ].join('\n');

  const url = 'https://api.telegram.org/bot' + token + '/sendMessage';
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, text: text, parse_mode: 'HTML' }),
    muteHttpExceptions: true,
  });
}

/**
 * Идемпотентно настраивает ежедневный автозапуск конвейера в 08:00.
 */
function setupDailyTrigger() {
  const handler = 'runDailyPipeline';
  const existing = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === handler;
  });
  if (!existing) {
    ScriptApp.newTrigger(handler).timeBased().everyDays(1).atHour(8).create();
  }
}

function runDailyPipeline() {
  syncCbrRates();
  cleanAndNormalizeSheet();
  reconcileAndHighlight();
}

/* -------------------- Internal Helpers -------------------- */

function _getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function _loadRatesFromSheet(ss) {
  const sheet = ss.getSheetByName(PF_CONFIG.FX_SHEET);
  const fallback = { RUB: 1.0, USD: 92.5, EUR: 100.2, CNY: 12.8 };
  if (!sheet) return fallback;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const code = String(data[i][0] || '').trim().toUpperCase();
    const rate = Number(data[i][1]);
    if (code && rate > 0) fallback[code] = rate;
  }
  return fallback;
}

function _normalizeSku(raw) {
  const upper = raw.toUpperCase();
  let fixed = false;
  let translated = '';
  for (let i = 0; i < upper.length; i++) {
    const ch = upper[i];
    if (CYR_TO_LAT[ch]) {
      translated += CYR_TO_LAT[ch];
      fixed = true;
    } else {
      translated += ch;
    }
  }
  const sku = translated
    .replace(/[\s_./]+/g, '-')
    .replace(/[^A-Z0-9-]+/g, '')
    .replace(/-{2,}/g, '-')
    .replace(/^-|-$/g, '');
  return { sku: sku, fixed: fixed };
}

function _parsePrice(rawPrice, rawCurrency, rates) {
  const str = String(rawPrice || '').trim();
  if (!str) return { rub: null, orig: null, currency: 'RUB' };

  let currency = String(rawCurrency || '').trim().toUpperCase();
  if (!currency) {
    if (str.indexOf('$') !== -1 || str.toUpperCase().indexOf('USD') !== -1) currency = 'USD';
    else if (str.indexOf('€') !== -1 || str.toUpperCase().indexOf('EUR') !== -1) currency = 'EUR';
    else if (str.indexOf('¥') !== -1 || str.toUpperCase().indexOf('CNY') !== -1) currency = 'CNY';
    else currency = 'RUB';
  }

  let cleaned = str.replace(/[^\d.,-]/g, '');
  if (cleaned.indexOf(',') !== -1 && cleaned.indexOf('.') !== -1) {
    cleaned = cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')
      ? cleaned.replace(/\./g, '').replace(',', '.')
      : cleaned.replace(/,/g, '');
  } else if (cleaned.indexOf(',') !== -1) {
    cleaned = cleaned.replace(',', '.');
  }

  const orig = parseFloat(cleaned);
  if (!isFinite(orig) || orig <= 0) return { rub: null, orig: null, currency: currency };
  const rate = rates[currency] || 1.0;
  return { rub: Math.round(orig * rate * 100) / 100, orig: orig, currency: currency };
}

function _parseStock(raw) {
  if (typeof raw === 'number') return raw < 0 ? 0 : Math.round(raw);
  const s = String(raw || '').trim().toLowerCase();
  if (!s || s === '-' || s === 'нет' || s.indexOf('под заказ') !== -1 || s.startsWith('-')) return 0;
  const m = s.match(/\d+/);
  if (m) return parseInt(m[0], 10);
  if (s.indexOf('в наличии') !== -1 || s === 'да') return 10;
  return 0;
}

function _normalizePhone(raw) {
  let d = String(raw || '').replace(/\D/g, '');
  if (d.length === 10 && d.startsWith('9')) d = '7' + d;
  if (d.length === 11 && d.startsWith('8')) d = '7' + d.slice(1);
  if (d.length === 11 && d.startsWith('7')) {
    return '+7 (' + d.slice(1, 4) + ') ' + d.slice(4, 7) + '-' + d.slice(7, 9) + '-' + d.slice(9, 11);
  }
  return String(raw || '').trim();
}
