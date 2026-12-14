/**
 * WB Позиции v3.0 — позиции товаров Wildberries в поиске и в рекомендациях («похожие»).
 *
 * Работает без токенов и кук: запросы идут с серверов Google, и WB отвечает на них без авторизации.
 * Позиции — как у неавторизованного покупателя (без персональной выдачи).
 *
 * Функции:
 *   =FIND_WB_POSITION(артикул; "запрос"; ["город"])
 *   =FIND_REK_POSITION(ваш_артикул; артикул_конкурента; ["город"])
 */

// ───────────── Настройки ─────────────
const PAGE_SIZE = 100;          // WB отдаёт 100 товаров на страницу
const MAX_PAGES = 10;           // 10 страниц = первые 1000 позиций (у формул Таблиц лимит 30 секунд)
const REK_MAX_PAGES = 3;        // рекомендации: первые ~300 позиций
const DELAY_MS = 300;           // пауза между страницами
const CACHE_SECONDS = 1800;     // кэш результатов — 30 минут
const DEFAULT_UA = 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36';

const SEARCH_URL = 'https://www.wildberries.ru/__internal/search/exactmatch/ru/common/v18/search';
const RECOM_URL = 'https://www.wildberries.ru/__internal/recom/recom/ru/common/v8/search';

// Коды городов → параметр dest
const CITY_MAPPING = {
  "SPB": -1181900,  // Санкт-Петербург (по умолчанию)
  "MSK": -445298,   // Москва
  "EKB": -5818883,  // Екатеринбург
  "KZN": -2133462,  // Казань
  "KRY": 12358058,  // Краснодар
  "NSK": -364763    // Новосибирск
};

const PROP_VERSION = 'WB_CACHE_VERSION'; // меняется при сбросе кэша

// ───────────── Формулы ─────────────

/**
 * Позиция товара в поисковой выдаче Wildberries.
 * @param {string} articleNumber Артикул товара
 * @param {string} searchQuery Поисковый запрос
 * @param {string} [city] Код города: SPB (по умолчанию), MSK, EKB, KZN, KRY, NSK
 * @return {string} Позиция или статус
 * @customfunction
 */
function FIND_WB_POSITION(articleNumber, searchQuery, city) {
  if (!articleNumber || !searchQuery) return "⚠️ Укажите артикул и запрос";
  try {
    const query = searchQuery.toString().trim().toLowerCase();
    return findPosition_(SEARCH_URL, query, articleNumber.toString().trim(), city, MAX_PAGES, 'search', { sort: 'popular' });
  } catch (e) {
    return "⚠️ " + e.message;
  }
}

/**
 * Позиция вашего товара в блоке «Похожие» у товара конкурента.
 * @param {string} myArticle Ваш артикул
 * @param {string} competitorArticle Артикул конкурента
 * @param {string} [city] Код города: SPB (по умолчанию), MSK, EKB, KZN, KRY, NSK
 * @return {string} Позиция или статус
 * @customfunction
 */
function FIND_REK_POSITION(myArticle, competitorArticle, city) {
  if (!myArticle || !competitorArticle) return "⚠️ Укажите оба артикула";
  try {
    const query = "похожие " + competitorArticle.toString().trim();
    return findPosition_(RECOM_URL, query, myArticle.toString().trim(), city, REK_MAX_PAGES, 'rek', {});
  } catch (e) {
    return "⚠️ " + e.message;
  }
}

// ───────────── Логика ─────────────

function findPosition_(baseUrl, query, article, city, maxPages, kind, extraParams) {
  const cityKey = (city || "SPB").toString().trim().toUpperCase();
  if (!(cityKey in CITY_MAPPING)) {
    throw new Error("Неизвестный город «" + city + "». Доступны: " + Object.keys(CITY_MAPPING).join(", "));
  }
  const settings = getSettings_();
  const cache = CacheService.getScriptCache();
  const listKey = cacheKey_([kind, settings.version, cityKey, query]);
  const hitKey = cacheKey_([kind, settings.version, cityKey, query, article]);

  // 1. Позиция этого артикула уже в кэше
  const cachedHit = cache.get(hitKey);
  if (cachedHit) return cachedHit;

  // 2. Полный список ID по запросу уже в кэше — ищем в нём
  const cachedList = cache.get(listKey);
  if (cachedList) {
    const ids = JSON.parse(cachedList);
    const idx = ids.indexOf(Number(article));
    return idx >= 0 ? String(idx + 1) : notFound_(ids.length);
  }

  // 3. Загружаем страницы, пока не найдём артикул или не кончится выдача
  const ids = [];
  for (let page = 1; page <= maxPages; page++) {
    if (page > 1) Utilities.sleep(DELAY_MS);
    const products = fetchPage_(baseUrl, query, CITY_MAPPING[cityKey], page, settings, extraParams);
    if (!products.length) break;
    products.forEach(p => ids.push(Number(p.id)));
    const idx = ids.indexOf(Number(article));
    if (idx >= 0) {
      const result = String(idx + 1);
      cache.put(hitKey, result, CACHE_SECONDS);
      return result;
    }
    if (products.length < PAGE_SIZE - 5) break; // последняя страница выдачи
  }

  // Не нашли: кэшируем весь просмотренный список (если влезает в лимит кэша 100 КБ)
  try { cache.put(listKey, JSON.stringify(ids), CACHE_SECONDS); } catch (e) { /* слишком большой — не страшно */ }
  return notFound_(ids.length);
}

function notFound_(scanned) {
  return scanned ? "Нет в первых " + scanned : "Пустая выдача";
}

function fetchPage_(baseUrl, query, dest, page, settings, extraParams) {
  const params = Object.assign({
    appType: 64, curr: 'rub', dest: dest, hide_dtype: 9, hide_vflags: 4294967296,
    inheritFilters: 'false', lang: 'ru', page: page, query: query,
    resultset: 'catalog', spp: 30, suppressSpellcheck: 'false'
  }, extraParams);
  const url = baseUrl + '?' + Object.keys(params)
    .map(k => k + '=' + encodeURIComponent(params[k])).join('&');

  const options = {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'Accept': '*/*',
      'Accept-Language': 'ru-RU,ru;q=0.9',
      'User-Agent': DEFAULT_UA,
      'Referer': 'https://www.wildberries.ru/catalog/0/search.aspx?search=' + encodeURIComponent(query)
    }
  };

  let response = null;
  for (let attempt = 1; attempt <= 3; attempt++) {
    response = UrlFetchApp.fetch(url, options);
    const code = response.getResponseCode();
    if (code === 429 || code >= 500) { Utilities.sleep(800 * attempt); continue; }
    break;
  }

  const code = response.getResponseCode();
  if (code === 498 || code === 403 || code === 401) {
    throw new Error("WB не пустил (" + code + "). Повторите позже; если не проходит — напишите в чат поддержки");
  }
  if (code !== 200) {
    throw new Error("WB ответил " + code);
  }
  const data = JSON.parse(response.getContentText() || '{}');
  return data.products || (data.data && data.data.products) || [];
}

// ───────────── Служебное ─────────────

function getSettings_() {
  return { version: PropertiesService.getScriptProperties().getProperty(PROP_VERSION) || '0' };
}

function cacheKey_(parts) {
  // ключи CacheService ограничены 250 символами — хэшируем
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, parts.join('|'), Utilities.Charset.UTF_8);
  return 'wb3_' + Utilities.base64EncodeWebSafe(digest);
}

// ───────────── Меню ─────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('WB Позиции')
    .addItem('Проверить подключение', 'testConnection')
    .addItem('Сбросить кэш', 'clearWBCache')
    .addSeparator()
    .addItem('О скрипте', 'showAbout')
    .addToUi();
}

function testConnection() {
  const ui = SpreadsheetApp.getUi();
  try {
    const s = getSettings_();
    const search = fetchPage_(SEARCH_URL, 'носки', CITY_MAPPING.SPB, 1, s, { sort: 'popular' });
    const rek = search.length
      ? fetchPage_(RECOM_URL, 'похожие ' + search[0].id, CITY_MAPPING.SPB, 1, s, {})
      : [];
    ui.alert('Подключение работает',
      'Поиск: ' + search.length + ' товаров на странице.\nРекомендации: ' + rek.length + ' товаров.',
      ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Не работает', e.message, ui.ButtonSet.OK);
  }
}

function clearWBCache() {
  // CacheService нельзя очистить целиком — меняем «версию», и старые ключи перестают использоваться
  PropertiesService.getScriptProperties().setProperty(PROP_VERSION, String(Date.now()));
  SpreadsheetApp.getUi().alert('Кэш сброшен',
    'Чтобы формулы пересчитались, измените любую ячейку-аргумент или вставьте формулы заново.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function showAbout() {
  SpreadsheetApp.getUi().alert('WB Позиции v3.0',
    'Поиск:  =FIND_WB_POSITION(артикул; "запрос"; "SPB")\n' +
    'Похожие: =FIND_REK_POSITION(ваш_артикул; артикул_конкурента; "SPB")\n\n' +
    'Города: SPB (по умолчанию), MSK, EKB, KZN, KRY, NSK\n\n' +
    'Результат: число — позиция; «Нет в первых N» — товар не найден;\n' +
    '«⚠️ …» — ошибка, текст подскажет причину.\n\n' +
    'Чат поддержки: https://t.me/+pOKAcasVXsU0YWQx',
    SpreadsheetApp.getUi().ButtonSet.OK);
}
