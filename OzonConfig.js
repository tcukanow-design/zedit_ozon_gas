// OzonConfig.gs
// Общие настройки проекта

const OZON_BASE_URL = 'https://api-seller.ozon.ru';

// Листы
const SHEET_PRODUCTS = 'все товары';

// Пакеты/ограничения
const MAX_ROWS_PER_RUN = 200; // сколько строк обрабатываем за 1 запуск
const DELAY_MS = 250;         // пауза между запросами (мс), при 429 увеличь до 400-700
