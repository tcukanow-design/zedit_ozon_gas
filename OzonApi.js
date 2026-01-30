// OzonApi.gs
// Универсальные функции для запросов к Ozon Seller API + утилиты для Google Sheets

function getOzonHeaders_() {
  const props = PropertiesService.getScriptProperties();
  const clientId = (props.getProperty('OZON_CLIENT_ID') || '').trim();
  const apiKey = (props.getProperty('OZON_API_KEY') || '').trim();

  if (!clientId || !apiKey) {
    throw new Error('Нет OZON_CLIENT_ID или OZON_API_KEY в Script properties (Project properties -> Script properties).');
  }

  return {
    'Client-Id': clientId,
    'Api-Key': apiKey,
    'Content-Type': 'application/json',
    'Accept': 'application/json',
  };
}

function ozonPost_(path, payloadObj) {
  const url = `${OZON_BASE_URL}${path}`;
  const headers = getOzonHeaders_();

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers,
    muteHttpExceptions: true,
    payload: JSON.stringify(payloadObj),
  };

  const resp = UrlFetchApp.fetch(url, options);
  const code = resp.getResponseCode();
  const text = resp.getContentText() || '';

  // Ozon иногда возвращает не-JSON при ошибках/прокси
  let json = null;
  try { json = text ? JSON.parse(text) : null; } catch (e) {}

  if (code < 200 || code >= 300) {
    const msg = json?.message || json?.error || text || `HTTP ${code}`;
    throw new Error(`Ошибка Ozon HTTP ${code}: ${msg}`);
  }

  if (json === null) {
    throw new Error(`Ozon вернул не-JSON. HTTP ${code} body: ${text.slice(0, 300)}`);
  }

  return json;
}

function sleep_(ms) {
  Utilities.sleep(ms);
}

function toInt64_(v) {
  // В таблице может быть число или строка. Нам нужен integer.
  if (v === null || v === undefined || v === '') return null;
  const s = String(v).trim();
  // убираем пробелы/неразрывные, если вдруг
  const cleaned = s.replace(/\s|\u00A0/g, '');
  const n = Number(cleaned);
  if (!Number.isFinite(n) || !Number.isInteger(n)) {
    throw new Error(`Некорректный int64: "${v}"`);
  }
  return n;
}

function openSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error(`Лист не найден: "${name}"`);
  return sh;
}

function getHeaderMap_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(x => String(x || '').trim());
  const map = new Map();
  headers.forEach((h, i) => {
    if (h) map.set(h, i + 1); // 1-based
  });
  return map;
}

function ensureColumn_(sheet, headerName) {
  const map = getHeaderMap_(sheet);
  if (map.has(headerName)) return map.get(headerName);

  const col = Math.max(sheet.getLastColumn(), 0) + 1;
  sheet.getRange(1, col).setValue(headerName);
  return col;
}
