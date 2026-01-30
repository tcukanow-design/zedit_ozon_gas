// Sku_AllProducts.gs
// Добавляет/обновляет sku в листе "все товары" по product_id

function updateSku_AllProducts() {
  const sh = openSheet_(SHEET_PRODUCTS);
  const headerMap = getHeaderMap_(sh);

  const colProductId = headerMap.get('product_id');
  if (!colProductId) throw new Error('В листе "все товары" нет колонки product_id');

  const colSku = ensureColumn_(sh, 'sku');

  const props = PropertiesService.getScriptProperties();
  const stateKey = 'SKU_NEXT_ROW';
  const startRow = Number(props.getProperty(stateKey) || '2');

  const lastRow = sh.getLastRow();
  if (startRow > lastRow) {
    props.setProperty(stateKey, '2');
    return;
  }

  const endRow = Math.min(lastRow, startRow + MAX_ROWS_PER_RUN - 1);
  const numRows = endRow - startRow + 1;

  // Читаем кусок таблицы
  const range = sh.getRange(startRow, 1, numRows, Math.max(sh.getLastColumn(), colSku));
  const values = range.getValues();

  // Собираем product_id для запроса и маппинг pid -> индекс строки в values
  const productIds = [];
  const idxByPid = new Map();

  for (let i = 0; i < values.length; i++) {
    const pidCell = values[i][colProductId - 1];
    if (pidCell === '' || pidCell === null) continue;

    const pid = toInt64_(pidCell);
    productIds.push(pid);
    idxByPid.set(pid, i);
  }

  if (!productIds.length) {
    props.setProperty(stateKey, String(endRow + 1));
    return;
  }

  // Запрос к Ozon: /v3/product/info/list
  const resp = ozonPost_('/v3/product/info/list', { product_id: productIds });

  const items = resp?.items || resp?.result?.items || [];
  for (const it of items) {
    const pid = it.id ?? it.product_id;
    const sku = it.sku;
    if (pid === undefined || sku === undefined) continue;

    const i = idxByPid.get(Number(pid));
    if (i === undefined) continue;

    values[i][colSku - 1] = sku;
  }

  // Пишем обратно
  range.setValues(values);

  // Следующий кусок
  if (endRow >= lastRow) {
    props.setProperty(stateKey, '2');
  } else {
    props.setProperty(stateKey, String(endRow + 1));
  }

  sleep_(DELAY_MS);
}
