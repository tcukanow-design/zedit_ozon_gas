/**
 * OZON → Google Sheets (Seller API)
 * Лист назначения: "все товары"
 *
 * Настройка:
 * 1) В Apps Script → Project Settings → Script Properties добавь:
 *    OZON_CLIENT_ID = <твой Client-Id>
 *    OZON_API_KEY   = <твой Api-Key>
 *
 * Запуск:
 * - updateAllProducts()
 */


const SHEET_ALL_PRODUCTS = 'все товары';

// ====== Public entrypoint ======

function updateAllProducts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet_(ss, SHEET_ALL_PRODUCTS);

  // 1) Получаем список product_id (все товары)
  const productIds = fetchAllProductIds_(); // number[]
  if (!productIds.length) {
    throw new Error('Не получили ни одного product_id. Проверь доступы и фильтр.');
  }

  // 2) Тянем карточки одним батчем (до 1000 product_id за раз)
  const items = fetchProductInfoByProductIds_(productIds); // array of objects

  // 3) Пишем в лист плоскую таблицу (1 товар = 1 строка)
  writeAllProducts_(sheet, items);
}

// ====== OZON API helpers ======

function ozonPost_(path, payloadObj) {
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty('OZON_CLIENT_ID');
  const apiKey = props.getProperty('OZON_API_KEY');

  if (!clientId || !apiKey) {
    throw new Error('Нет OZON_CLIENT_ID или OZON_API_KEY в Script Properties.');
  }

  const url = OZON_BASE_URL + path;

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      'Client-Id': clientId,
      'Api-Key': apiKey
    },
    payload: JSON.stringify(payloadObj)
  });

  const code = res.getResponseCode();
  const text = res.getContentText();

  let json;
  try {
    json = JSON.parse(text);
  } catch (e) {
    throw new Error('Ozon вернул не-JSON. HTTP ' + code + ' body: ' + text.slice(0, 500));
  }

  if (code < 200 || code >= 300) {
    // Пытаемся достать сообщение об ошибке
    const msg =
      (json && json.message) ||
      (json && json.error && json.error.message) ||
      text;
    throw new Error('Ошибка Ozon HTTP ' + code + ': ' + msg);
  }

  return json;
}

// ====== Fetch product list ======

function fetchAllProductIds_() {
  // По твоей схеме: filter.visibility обязателен, limit<=1000, last_id=""
  const payload = {
    filter: { visibility: 'ALL' },
    last_id: '',
    limit: 1000
  };

  const json = ozonPost_('/v3/product/list', payload);

  const items = (json && json.result && json.result.items) ? json.result.items : [];
  // В этом методе product_id обычно лежит в items.product_id
  const productIds = items
    .map(it => it.product_id)
    .filter(v => typeof v === 'number' && isFinite(v));

  // Если вдруг API вернул меньше, чем total и нужна пагинация — добавим позже.
  // При 600 товаров должно хватить 1 страницы.
  return productIds;
}

// ====== Fetch product info list ======

function fetchProductInfoByProductIds_(productIds) {
  // Ozon ограничивает до 1000 идентификаторов
  const chunks = chunkArray_(productIds, 1000);
  const allItems = [];

  for (let i = 0; i < chunks.length; i++) {
    const payload = { product_id: chunks[i] };
    const json = ozonPost_('/v3/product/info/list', payload);

    const items = (json && json.items) ? json.items : [];
    // Нормализуем немного: items.id — это product_id
    for (const it of items) {
      allItems.push(it);
    }

    Utilities.sleep(250); // маленькая пауза, чтобы не давить API
  }

  return allItems;
}

// ====== Write to sheet ======

function writeAllProducts_(sheet, items) {
  // Плоские колонки: только то, что не ломает 1 строка = 1 товар
  // barcodes/images берем только первый элемент.
  const headers = [
    'product_id',
    'offer_id',
    'name',
    'price',
    'old_price',
    'min_price',
    'currency_code',
    'vat',
    'is_archived',
    'is_autoarchived',
    'barcode',
    'image_1'
  ];

  const rows = items.map(it => {
    const productId = it.id ?? ''; // items.id = product_id
    const offerId = it.offer_id ?? '';
    const name = it.name ?? '';
    const price = it.price ?? '';
    const oldPrice = it.old_price ?? '';
    const minPrice = it.min_price ?? '';
    const currency = it.currency_code ?? '';
    const vat = it.vat ?? '';
    const isArchived = it.is_archived ?? '';
    const isAutoArchived = it.is_autoarchived ?? '';

    const barcode = Array.isArray(it.barcodes) && it.barcodes.length ? it.barcodes[0] : '';
    const image1 = Array.isArray(it.images) && it.images.length ? it.images[0] : '';

    return [
      productId,
      offerId,
      name,
      price,
      oldPrice,
      minPrice,
      currency,
      vat,
      isArchived,
      isAutoArchived,
      barcode,
      image1
    ];
  });

  // Перезаписываем лист целиком
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (rows.length) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }

  // Чуть удобства
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

// ====== Utils ======

function getOrCreateSheet_(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function chunkArray_(arr, size) {
  const out = [];
  for (let i = 0; i < arr.length; i += size) {
    out.push(arr.slice(i, i + size));
  }
  return out;
}



/**
 * Ozon -> Google Sheets (описания товаров)
 *
 * Лист: "все товары"
 * Обязательные колонки в первой строке: offer_id
 * Результат: колонка description (создастся, если нет)
 *
 * Script Properties (Файл -> Project properties -> Script properties):
 *   OZON_CLIENT_ID = <Client-Id>
 *   OZON_API_KEY   = <Api-Key>
 */


const SHEET_NAME = 'все товары';



function updateProductDescriptions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error(`Не найден лист "${SHEET_NAME}"`);

  const data = sh.getDataRange().getValues();
  if (data.length < 2) throw new Error('На листе нет данных (кроме шапки).');

  const header = data[0].map(h => String(h).trim());
  const colOfferId = header.indexOf('offer_id');
  if (colOfferId === -1) throw new Error('В шапке нет колонки offer_id');

  // description колонка
  let colDesc = header.indexOf('description');
  if (colDesc === -1) {
    colDesc = header.length;
    sh.getRange(1, colDesc + 1).setValue('description');
  }

  // Чтобы можно было продолжать с места остановки
  const props = PropertiesService.getScriptProperties();
  const startRow = Number(props.getProperty('DESC_NEXT_ROW') || '2'); // 1-based row index, 2 = первая строка данных
  const lastRow = sh.getLastRow();

  const endRow = Math.min(lastRow, startRow + MAX_ROWS_PER_RUN - 1);

  // Считаем диапазон одним куском
  const range = sh.getRange(startRow, 1, endRow - startRow + 1, sh.getLastColumn());
  const rows = range.getValues();

  let updated = 0;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];

    const offerId = String(row[colOfferId] || '').trim();
    if (!offerId) continue;

    // Если уже заполнено описание — пропускаем
    const existingDesc = String(row[colDesc] || '').trim();
    if (existingDesc) continue;

    const desc = fetchProductDescriptionByOfferId_(offerId);
    if (desc !== null) {
      row[colDesc] = desc;
      updated++;
    }

    Utilities.sleep(DELAY_MS);
  }

  // Записываем обратно только обработанный диапазон
  range.setValues(rows);

  // Запоминаем прогресс
  if (endRow >= lastRow) {
    props.deleteProperty('DESC_NEXT_ROW'); // всё обработали
  } else {
    props.setProperty('DESC_NEXT_ROW', String(endRow + 1));
  }

  Logger.log(`Готово. Обновлено описаний: ${updated}. Обработано строк: ${rows.length}. Следующая строка: ${endRow >= lastRow ? '—' : (endRow + 1)}`);
}

function fetchProductDescriptionByOfferId_(offerId) {
  const path = '/v1/product/info/description';

  // По доке: передаём либо offer_id, либо product_id (один). Мы берём offer_id.
  const bodyObj = {
    offer_id: offerId
  };

  const resp = ozonPost_(path, bodyObj);

  // Ожидаем result.description
  const result = resp && resp.result ? resp.result : null;
  if (!result) return null;

  const description = (result.description === undefined || result.description === null)
    ? ''
    : String(result.description);

  return description;
}

function ozonPost_(path, bodyObj) {
  const cfg = getOzonConfig_();

  const url = OZON_BASE_URL + path;

  const options = {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      'Client-Id': cfg.clientId,
      'Api-Key': cfg.apiKey
    },
    payload: JSON.stringify(bodyObj)
  };

  const res = UrlFetchApp.fetch(url, options);
  const code = res.getResponseCode();
  const text = res.getContentText();

  // Иногда Ozon может вернуть HTML/текст — ловим это явно
  let json;
  try {
    json = JSON.parse(text);
  } catch (e) {
    throw new Error(`Ozon вернул не-JSON. HTTP ${code}. Body: ${text.substring(0, 300)}`);
  }

  if (code >= 200 && code < 300) return json;

  // Пробрасываем понятную ошибку
  const msg = json && json.message ? json.message : text;
  throw new Error(`Ошибка Ozon HTTP ${code}: ${msg}`);
}

function getOzonConfig_() {
  const props = PropertiesService.getScriptProperties();
  const clientId = String(props.getProperty('OZON_CLIENT_ID') || '').trim();
  const apiKey = String(props.getProperty('OZON_API_KEY') || '').trim();

  if (!clientId || !apiKey) {
    throw new Error('Не заданы Script Properties: OZON_CLIENT_ID и/или OZON_API_KEY');
  }

  return { clientId, apiKey };
}

/**
 * Сбросить прогресс (если хочешь пройтись заново)
 */
function resetDescriptionProgress() {
  PropertiesService.getScriptProperties().deleteProperty('DESC_NEXT_ROW');
}
