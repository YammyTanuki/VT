/**
 * 🌸 Лавка Пумпон — API (Google Apps Script, V8)
 *
 * Один файл на всё: вход (Twitch OAuth + пароль Лавки), каталог из таблицы,
 * заказы с настоящим списанием пумпонов, уведомление хозяйке в Telegram.
 *
 * Как подключить — см. README.md рядом с этим файлом.
 * Секреты живут ТОЛЬКО в Project Settings → Script Properties:
 *   SPREADSHEET_ID, AUTH_PEPPER,
 *   TWITCH_CLIENT_ID, TWITCH_CLIENT_SECRET,
 *   TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID,
 *   ALLOWED_REDIRECT_URIS, ADMIN_LOGINS
 *
 * Протокол: POST text/plain с JSON { action, ... } → JSON { ok, ... }
 * (text/plain не вызывает CORS-preflight, поэтому сайт на GitHub Pages может звать /exec).
 */

var LAVKA = {
  VERSION: '3.2.0',
  DEFAULT_SPREADSHEET_ID: '1STqysAqQ9rt5weMD57CLxmxkGabGLnfCVcTizRtOlX8',
  DEFAULT_REDIRECT_URIS: ['https://yammytanuki.github.io/VT/', 'http://localhost:8000/'],
  SESSION_DAYS: 30,
  MAX_FAILS: 5,
  LOCK_MINUTES: 5,
  STATE_TTL_SEC: 600,
  FIRST_ENTRY_BONUS: 50,
  USERS_HEADERS: ['ключ', 'twitch_id', 'ник', 'баланс', 'всего_заработано', 'всего_потрачено', 'дата_регистрации', 'статус'],
  ACCESS_HEADERS: ['login', 'ник', 'user_key', 'pass_hash', 'salt', 'twitch_id', 'создано', 'ошибок_входа', 'блокировка_до'],
  SESSIONS_HEADERS: ['token_hash', 'user_key', 'создана', 'истекает', 'отозвана', 'способ'],
  DRAFTS_HEADERS: ['request_id', 'user_key', 'twitch_id', 'ник', 'sku', 'expected_price', 'memes', 'details', 'contact', 'state', 'submitted', 'generation', 'создано', 'обновлено'],
  ORDERS_HEADERS: ['id_заказа', 'дата', 'twitch_id', 'ник', 'id_товара', 'название', 'цена', 'детали', 'статус', 'ответ_модератора', 'дата_выполнения'],
  TRANSACTIONS_HEADERS: ['id', 'дата', 'twitch_id', 'ник', 'тип', 'монеты', 'причина', 'баланс_после', 'кто_выполнил'],
  CATALOG_HEADERS: ['id', 'Название', 'Категория', 'Пумпоны', 'Рубли', 'Описание', 'Лимит', 'Иконка']
};

// ─────────────────────────── вход в API ───────────────────────────

function doGet(e) {
  try {
    var q = (e && e.parameter) || {};
    var action = String(q.action || 'ping');
    if (action === 'twitchBegin') return json_(twitchBegin_(q));
    if (action === 'ping' || action === 'catalog') return json_(ping_());
    return json_(fail_('unknown_action', 'Неизвестное действие.'));
  } catch (err) {
    return json_(serverError_(err));
  }
}

function doPost(e) {
  try {
    var body = parseBody_(e);
    var action = String(body.action || 'ping');
    switch (action) {
      case 'ping': return json_(ping_());
      case 'catalog': return json_(publicCatalog_(body));
      case 'register': return json_(withLock_(function () { return register_(body); }));
      case 'login': return json_(withLock_(function () { return login_(body); }));
      case 'me': return json_(me_(body));
      case 'logout': return json_(withLock_(function () { return logout_(body); }));
      case 'setPassword': return json_(withLock_(function () { return setPassword_(body); }));
      case 'twitchBegin': return json_(twitchBegin_(body));
      case 'twitchCallback': return json_(withLock_(function () { return twitchCallback_(body); }));
      case 'pumponDraftCurrent': return json_(withLock_(function () { return pumponDraftCurrent_(body); }));
      case 'pumponDraftPrepare': return json_(withLock_(function () { return pumponDraftPrepare_(body); }));
      case 'pumponDraftSubmit': return json_(withLock_(function () { return pumponDraftSubmit_(body); }));
      case 'pumponDraftResolve': return json_(withLock_(function () { return pumponDraftResolve_(body); }));
      case 'rubReserve': return json_(withLock_(function () { return rubReserve_(body); }));
      case 'rubNotify': return json_(withLock_(function () { return rubNotify_(body); }));
      case 'rubPending': return json_(rubPending_(body));
      case 'ideaSubmit': return json_(withLock_(function () { return ideaSubmit_(body); }));
      case 'adminDashboard': return json_(adminDashboard_(body));
      case 'adminHistory': return json_(adminHistory_(body));
      case 'adminSetPrice': return json_(withLock_(function () { return adminSetPrice_(body); }));
      case 'adminSetAvailability': return json_(withLock_(function () { return adminSetAvailability_(body); }));
      case 'adminPumponOrders': return json_(adminPumponOrders_(body));
      case 'adminPumponTransition': return json_(withLock_(function () { return adminPumponTransition_(body); }));
      case 'adminRubTransition': return json_(withLock_(function () { return adminRubTransition_(body); }));
      case 'adminIdeaTransition': return json_(withLock_(function () { return adminIdeaTransition_(body); }));
      case 'createOrder': return json_(withLock_(function () { return createOrder_(body); }));
      default: return json_(fail_('unknown_action', 'Неизвестное действие API.'));
    }
  } catch (err) {
    return json_(serverError_(err));
  }
}

/**
 * Запустить один раз из редактора Apps Script: создаёт листы, соль и печеньку.
 * Ничего не затирает в существующих данных.
 */
/** Публичное имя для выбора в редакторе Apps Script (как в прежней версии проекта). */
function setupLavka() { return setupLavka_(); }

function setupLavka_() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SPREADSHEET_ID')) {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    props.setProperty('SPREADSHEET_ID', active ? active.getId() : LAVKA.DEFAULT_SPREADSHEET_ID);
  }
  if (!props.getProperty('AUTH_PEPPER')) props.setProperty('AUTH_PEPPER', randomHex_(32));
  if (!props.getProperty('ALLOWED_REDIRECT_URIS')) props.setProperty('ALLOWED_REDIRECT_URIS', LAVKA.DEFAULT_REDIRECT_URIS.join(','));

  ensureSheet_('Пользователи', LAVKA.USERS_HEADERS);
  ensureSheet_('Доступ', LAVKA.ACCESS_HEADERS, authBook_());
  ensureSheet_('Сессии', LAVKA.SESSIONS_HEADERS, authBook_());
  ensureSheet_('Заказы', LAVKA.ORDERS_HEADERS);
  ensureSheet_('Черновики', LAVKA.DRAFTS_HEADERS);
  ensureSheet_('Транзакции', LAVKA.TRANSACTIONS_HEADERS);
  ensureSheet_('Каталог', LAVKA.CATALOG_HEADERS);
  ensureSheet_('Настройки', ['Ключ', 'Значение', 'Описание']);
  ensureSheet_('Журнал', ADMIN_HEADERS);

  try { CacheService.getScriptCache().removeAll(['lavka_catalog_v1', 'lavka_settings_v1']); } catch (e) {}

  var st = ping_();
  st.setup = {
    spreadsheetId: prop_('SPREADSHEET_ID'),
    separateAuthBook: Boolean(prop_('AUTH_SPREADSHEET_ID')),
    redirectUris: allowedRedirects_(),
    scripts: ['Пользователи', 'Доступ', 'Сессии', 'Заказы', 'Черновики', 'Транзакции', 'Каталог', 'Журнал'],
    telegramReady: hasTelegram_(),
    twitchReady: hasTwitch_()
  };
  Logger.log(JSON.stringify(st, null, 2));
  return st;
}

// ─────────────────────────── служебное ───────────────────────────

function ping_() {
  return {
    ok: true,
    app: 'lavka-pumpon',
    version: LAVKA.VERSION,
    build: 'fast-boot',
    telegram: hasTelegram_(),
    twitch: hasTwitch_(),
    // флаги, которые ждёт витрина от 17.12
    oauthReady: hasTwitch_(),
    pumponOrdersReady: true,
    rubOrdersReady: hasTelegram_(),
    availabilityReady: true,
    memeAvailable: true,
    devMock: false,
    time: new Date().toISOString()
  };
}

/**
 * Один запрос на загрузку страницы: каталог + состояние сервера + (если есть токен)
 * профиль и заказы. Так витрина делает 1 запрос вместо трёх.
 */
function publicCatalog_(body) {
  var out = shopCatalog_();
  out.settings = catalogSettings_();
  out.status = ping_();
  var token = str_(body && body.token);
  if (token) {
    var key = sessionKey_(token);
    if (key) {
      var found = findUserByKey_(key);
      if (found.rec) {
        var user = shopUser_(found.rec.row);
        user.orders = ordersOfKey_(key, 20);
        out.user = user;
        out.orders = user.orders;
      }
    }
  }
  return out;
}

/**
 * Хозяйке: прогрев. Один раз нажми Run — и раз в 5 минут Apps Script будет
 * «будить» лавку, чтобы первые запросы зрителей не ждали холодного старта.
 */
function vkluchiPodogrev() {
  var triggers = ScriptApp.getProjectTriggers();
  var already = false;
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === 'podogrevLavki') already = true;
  });
  if (already) {
    Logger.log('Прогрев уже включён — второй раз не нужно.');
    return true;
  }
  ScriptApp.newTrigger('podogrevLavki').timeBased().everyMinutes(5).create();
  Logger.log('✅ Прогрев включён: лавка будет просыпаться каждые 5 минут.');
  return true;
}

/** Служебное: вызывается триггером, ничего не пишет и не шлёт. */
function podogrevLavki() {
  try {
    ping_();
    cacheDoc_();
  } catch (err) {
    console.error('Прогрев: ' + err);
  }
  return 'ok';
}

/** Держим открытыми таблицу и книгу доступа, чтобы следующий запрос был быстрее. */
function cacheDoc_() {
  try { db_(); } catch (e) {}
  try { authBook_(); } catch (e) {}
}

function catalogSettings_() {
  return {
    donationUrl: settings_()['ссылка_доната'] || '',
    telegram: prop_('ADMIN_TELEGRAM'),
    channel: settings_()['канал'] || 'https://www.twitch.tv/yammytanuki'
  };
}

/** Каталог в «моём» формате (id/название/цены/лимит) — из листа «Каталог». */
// 60 секунд кэша: каталог читается почти на каждый запрос, а меняется раз в месяц
function catalogCache_() {
  try { return CacheService.getScriptCache(); } catch (e) { return null; }
}

function catalogMine_() {
  var cache = catalogCache_();
  if (cache) {
    try {
      var hit = cache.get('lavka_catalog_v1');
      if (hit) return JSON.parse(hit);
    } catch (e) {}
  }
  var items = [];
  try {
    var table = readTable_('Каталог', LAVKA.CATALOG_HEADERS);
    items = table.rows.map(function (r) {
      var o = r.row;
      var item = {
        id: str_(o['id']),
        name: str_(o['Название']),
        category: str_(o['Категория']),
        pompons: num_(o['Пумпоны']),
        rubles: num_(o['Рубли']),
        desc: str_(o['Описание']),
        limit: (function (l) { return l && l !== '0' ? l : ''; })(str_(o['Лимит'])),
        icon: str_(o['Иконка']) || '✦',
        available: !/^(нет|no|false|0|скрыт|скрыта|пауза)$/i.test(str_(o['Доступна']))
      };
      if (item.id === 'memes' || /мем/i.test(item.name)) {
        item.kind = 'meme';
        item.pomponsMin = num_(o['Пумпоны']) || memPrice_().pomponsMin;
        item.pomponsMax = memPrice_().pomponsMax;
        item.rublesMin = num_(o['Рубли']) || memPrice_().rublesMin;
        item.rublesMax = memPrice_().rublesMax;
        item.min = memPrice_().min;
        item.max = memPrice_().max;
        item.step = memPrice_().step;
      }
      if (!item.pompons && !item.rubles && item.kind !== 'meme') item.free = true;
      return item;
    }).filter(function (it) { return it.id && it.name; });
  } catch (err) {
    items = [];
  }
  if (cache && items.length) {
    try { cache.put('lavka_catalog_v1', JSON.stringify(items), 60); } catch (e) {}
  }
  return items;
}

function serverError_(err) {
  console.error('Lavka API error:', err && err.stack ? err.stack : err);
  return fail_('server_error', 'Не получилось выполнить запрос. Попробуй ещё раз чуть позже.');
}

function fail_(code, message, extra) {
  var out = { ok: false, error: code, message: message };
  if (extra) for (var k in extra) if (extra.hasOwnProperty(k)) out[k] = extra[k];
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function parseBody_(e) {
  if (!e || !e.postData || !e.postData.contents) return {};
  try { return JSON.parse(e.postData.contents); } catch (err) { return {}; }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy', 'Лавка занята пару секунд — попробуй ещё раз.');
  try {
    var out = fn();
    SpreadsheetApp.flush();
    return out;
  } finally {
    lock.releaseLock();
  }
}

function prop_(name) {
  return String(PropertiesService.getScriptProperties().getProperty(name) || '').trim();
}

function hasTelegram_() { return !!(prop_('TELEGRAM_BOT_TOKEN') && prop_('TELEGRAM_CHAT_ID')); }
function hasTwitch_() { return !!(prop_('TWITCH_CLIENT_ID') && prop_('TWITCH_CLIENT_SECRET')); }

function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function num_(v) {
  var s = String(v === null || v === undefined ? '' : v).replace(/\s|\u00a0/g, '').replace(',', '.');
  var n = Number(s);
  return isFinite(n) ? n : 0;
}

// ─────────────────────────── таблица ───────────────────────────

function db_() {
  var id = prop_('SPREADSHEET_ID') || LAVKA.DEFAULT_SPREADSHEET_ID;
  var book = SpreadsheetApp.openById(id);
  if (!book) throw new Error('Не открылась таблица ' + id);
  return book;
}

function authBook_() {
  var id = prop_('AUTH_SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : db_();
}

function sheetIn_(book, name) {
  var sh = book.getSheetByName(name);
  if (!sh) {
    sh = book.insertSheet(name);
  }
  return sh;
}

function sheet_(name) { return sheetIn_(db_(), name); }

function ensureSheet_(name, headers, book) {
  var sh = sheetIn_(book || db_(), name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readTable_(name, fallbackHeaders, book) {
  var sh = book ? sheetIn_(book, name) : sheet_(name);
  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), 1);
  if (lastRow === 0) return { sheet: sh, headers: fallbackHeaders.slice(), rows: [] };
  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var head = values[0].map(function (h) { return str_(h); });
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var empty = true;
    for (var j = 0; j < values[i].length; j++) if (str_(values[i][j]) !== '') { empty = false; break; }
    if (empty) continue;
    var obj = {};
    for (var c = 0; c < head.length; c++) if (head[c]) obj[head[c]] = values[i][c];
    rows.push({ index: i + 1, row: obj });
  }
  return { sheet: sh, headers: head, rows: rows };
}

function ensureHeaders_(table, expected) {
  // добавляет недостающие колонки в конец листа, не трогая данные
  var headers = table.headers;
  var need = [];
  (expected || []).forEach(function (h) {
    if (h && headers.indexOf(h) === -1 && need.indexOf(h) === -1) need.push(h);
  });
  if (need.length && table.sheet.getLastRow() > 0) {
    var start = headers.length + 1;
    table.sheet.getRange(1, start, 1, need.length).setValues([need]);
    table.headers = headers.concat(need);
  }
  return table;
}

function appendByHeaders_(table, obj) {
  var headers = table.headers.filter(function (h) { return !!h; });
  var missing = [];
  for (var k in obj) {
    if (obj.hasOwnProperty(k) && headers.indexOf(k) === -1) missing.push(k);
  }
  if (missing.length) {
    var start = table.headers.length + 1;
    var sh = table.sheet;
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, table.headers.length + missing.length)
        .setValues([table.headers.concat(missing)]).setFontWeight('bold');
      sh.setFrozenRows(1);
      table.headers = table.headers.concat(missing);
    } else {
      sh.getRange(1, start, 1, missing.length).setValues([missing]);
      table.headers = table.headers.concat(missing);
    }
    headers = table.headers.filter(function (h) { return !!h; });
  }
  var values = headers.map(function (h) {
    return obj.hasOwnProperty(h) ? obj[h] : '';
  });
  table.sheet.appendRow(values);
  return table.sheet.getLastRow();
}

function updateRow_(table, rowIndex, patch) {
  var headers = table.headers;
  var width = Math.max(headers.length, 1);
  var range = table.sheet.getRange(rowIndex, 1, 1, width);
  var values = range.getValues()[0];
  for (var k in patch) {
    if (!patch.hasOwnProperty(k)) continue;
    var idx = headers.indexOf(k);
    if (idx === -1) continue;
    values[idx] = patch[k];
  }
  range.setValues([values]);
}

function findRow_(table, pred) {
  for (var i = 0; i < table.rows.length; i++) if (pred(table.rows[i].row)) return table.rows[i];
  return null;
}

/** Число из листа «Настройки» с запасным значением, если ключа нет или он пустой. */
function settingNum_(cfg, key, fallback) {
  var raw = cfg ? cfg[key] : undefined;
  if (raw === undefined || raw === null || String(raw).replace(/\s/g, '') === '') return fallback;
  var n = Number(String(raw).replace(/\s|\u00a0/g, '').replace(',', '.'));
  return isFinite(n) ? n : fallback;
}

function settings_() {
  var cache = catalogCache_();
  if (cache) {
    try {
      var hit = cache.get('lavka_settings_v1');
      if (hit) return JSON.parse(hit);
    } catch (e) {}
  }
  var out = {};
  try {
    var t = readTable_('Настройки', ['Ключ', 'Значение', 'Описание']);
    t.rows.forEach(function (r) {
      var key = str_(r.row['Ключ']);
      if (key) out[key] = str_(r.row['Значение']);
    });
  } catch (err) {}
  if (cache) {
    try { cache.put('lavka_settings_v1', JSON.stringify(out), 120); } catch (e) {}
  }
  return out;
}

function memPrice_() {
  var s = settings_();
  var min = num_(s['мемы_мин']) || 100;
  var max = num_(s['мемы_макс']) || 1000;
  return {
    min: min,
    max: max,
    step: 50,
    pomponsMin: num_(s['мемы_пумпоны_мин']) || 1000,
    pomponsMax: num_(s['мемы_пумпоны_макс']) || 9439,
    rublesMin: num_(s['мемы_рубли_мин']) || 450,
    rublesMax: num_(s['мемы_рубли_макс']) || 3500
  };
}

// ─────────────────────────── пользователи и сессии ───────────────────────────

function keyOf_(row) {
  var k = str_(row['ключ']);
  if (k) return k;
  var tw = str_(row['twitch_id']);
  if (tw) return 'tw:' + tw;
  return 'lp:' + normLogin_(row['ник']);
}

function usersTable_() { return ensureHeaders_(readTable_('Пользователи', LAVKA.USERS_HEADERS), LAVKA.USERS_HEADERS); }
function accessTable_() { return ensureHeaders_(readTable_('Доступ', LAVKA.ACCESS_HEADERS, authBook_()), LAVKA.ACCESS_HEADERS); }
function sessionsTable_() { return ensureHeaders_(readTable_('Сессии', LAVKA.SESSIONS_HEADERS, authBook_()), LAVKA.SESSIONS_HEADERS); }

function findUserByKey_(key) {
  var t = usersTable_();
  var rec = findRow_(t, function (r) { return keyOf_(r) === key; });
  return rec ? { table: t, rec: rec } : { table: t, rec: null };
}

function userPublic_(row) {
  var key = keyOf_(row);
  return {
    nick: str_(row['ник']) || key,
    balance: num_(row['баланс']),
    earned: num_(row['всего_заработано']),
    spent: num_(row['всего_потрачено']),
    key: key
  };
}

function ensureUser_(key, nick, twitchId) {
  var found = findUserByKey_(key);
  var now = new Date();
  if (found.rec) {
    if (nick && str_(found.rec.row['ник']) !== nick) {
      updateRow_(found.table, found.rec.index, { 'ник': nick });
      found.rec.row['ник'] = nick;
    }
    return userPublic_(found.rec.row);
  }
  var cfg = settings_();
  var bonus = settingNum_(cfg, 'монет_за_первый_вход', LAVKA.FIRST_ENTRY_BONUS);
  var row = {
    'ключ': key,
    'twitch_id': twitchId || '',
    'ник': nick || key,
    'баланс': bonus,
    'всего_заработано': bonus,
    'всего_потрачено': 0,
    'дата_регистрации': now,
    'статус': 'активен'
  };
  appendByHeaders_(found.table, row);
  if (bonus > 0) {
    appendByHeaders_(readTable_('Транзакции', LAVKA.TRANSACTIONS_HEADERS), {
      'id': 'TX-WELCOME-' + randomHex_(4),
      'дата': now,
      'twitch_id': twitchId || '',
      'ник': row['ник'],
      'тип': 'бонус',
      'монеты': bonus,
      'причина': 'Приветственный бонус за первый вход',
      'баланс_после': bonus,
      'кто_выполнил': 'сайт'
    });
  }
  return userPublic_(row);
}

function ordersOfKey_(key, limit) {
  var t = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  var nick = '';
  var found = findUserByKey_(key);
  if (found.rec) nick = str_(found.rec.row['ник']);
  var mine = t.rows.filter(function (r) {
    var rKey = str_(r.row['twitch_id']) ? 'tw:' + str_(r.row['twitch_id']) : '';
    return rKey === key || (nick && str_(r.row['ник']) === nick);
  });
  mine.reverse();
  if (limit) mine = mine.slice(0, limit);
  return mine.map(function (r) {
    return {
      code: str_(r.row['id_заказа']),
      id: str_(r.row['id_товара']),
      name: str_(r.row['название']),
      sum: str_(r.row['цена']),
      details: str_(r.row['детали']),
      status: str_(r.row['статус']) || 'новый',
      date: r.row['дата'] instanceof Date ? r.row['дата'].toISOString() : str_(r.row['дата'])
    };
  });
}

function createSession_(key, how) {
  var token = randomHex_(32);
  var now = new Date();
  var expires = new Date(now.getTime() + LAVKA.SESSION_DAYS * 24 * 60 * 60 * 1000);
  var t = sessionsTable_();
  appendByHeaders_(t, {
    'token_hash': sha256_(token),
    'user_key': key,
    'создана': now,
    'истекает': expires,
    'отозвана': '',
    'способ': how || 'password'
  });
  return token;
}

function sessionKey_(token) {
  var raw = String(token || '').trim().toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(raw)) return '';
  var hash = sha256_(raw);
  var t = sessionsTable_();
  var rec = findRow_(t, function (r) { return str_(r['token_hash']) === hash && !str_(r['отозвана']); });
  if (!rec) return '';
  var exp = rec.row['истекает'];
  var expDate = exp instanceof Date ? exp : new Date(str_(exp));
  if (expDate && !isNaN(expDate.getTime()) && expDate.getTime() < Date.now()) return '';
  return str_(rec.row['user_key']) || '';
}

function revokeSession_(token) {
  var raw = String(token || '').trim().toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(raw)) return false;
  var hash = sha256_(raw);
  var t = sessionsTable_();
  var rec = findRow_(t, function (r) { return str_(r['token_hash']) === hash && !str_(r['отозвана']); });
  if (!rec) return false;
  updateRow_(t, rec.index, { 'отозвана': new Date() });
  return true;
}

function normLogin_(s) { return String(s === null || s === undefined ? '' : s).trim().toLowerCase(); }
function validLogin_(login) { return /^[a-z0-9_]{4,25}$/.test(login); }
function validPassHash_(h) {
  var s = String(h || '').toLowerCase();
  return /^[0-9a-f]{64}$/.test(s) ? s : '';
}

function pepper_() {
  var p = prop_('AUTH_PEPPER');
  if (!p) {
    p = randomHex_(32);
    PropertiesService.getScriptProperties().setProperty('AUTH_PEPPER', p);
  }
  return p;
}

function serverHash_(clientHash, salt) {
  return sha256_(pepper_() + ':' + salt + ':' + clientHash);
}

function sha256_(str) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(str), Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function randomHex_(byteCount) {
  var seed = Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random();
  var digest = sha256_(seed) + sha256_(seed + ':lavka');
  return digest.slice(0, byteCount * 2);
}

function randomCode_() {
  var alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var hex = randomHex_(4);
  var out = '';
  for (var i = 0; i < 4; i++) {
    out += alphabet[parseInt(hex.substr(i * 2, 2), 16) % alphabet.length];
  }
  return 'LP-' + out;
}

// ─────────────────────────── вход и профиль ───────────────────────────

function register_(body) {
  var rawNick = str_(body.nick || body.login);
  var login = normLogin_(rawNick);
  var passHash = validPassHash_(body.passHash);
  if (!validLogin_(login)) return fail_('bad_nick', 'Ник: 4–25 символов — латиница, цифры и «_».');
  if (!passHash) return fail_('bad_password', 'Пароль не прошёл проверку. Обнови страницу и попробуй снова.');

  var access = accessTable_();
  if (findRow_(access, function (r) { return normLogin_(r['login']) === login; })) {
    return fail_('nick_taken', 'Для этого ника уже задан пароль Лавки — просто войди или восстанови доступ через Twitch.');
  }

  var twUser = null;
  if (hasTwitch_()) {
    twUser = twitchUserByLogin_(login);
    if (twUser === null) {
      // ключи Twitch есть, но ник не найден — не блокируем, просто идём без twitch_id
      twUser = null;
    }
  }
  var nick = twUser ? (twUser.display_name || twUser.login) : rawNick;
  var twitchId = twUser ? String(twUser.id) : '';
  var key = twitchId ? 'tw:' + twitchId : 'lp:' + login;
  var user = ensureUser_(key, nick, twitchId);

  var salt = randomHex_(16);
  appendByHeaders_(access, {
    'login': login,
    'ник': user.nick,
    'user_key': key,
    'pass_hash': serverHash_(passHash, salt),
    'salt': salt,
    'twitch_id': twitchId,
    'создано': new Date(),
    'ошибок_входа': 0,
    'блокировка_до': ''
  });

  var token = createSession_(key, 'password');
  return { ok: true, token: token, user: withOrders_(user, key) };
}

function login_(body) {
  var login = normLogin_(body.nick || body.login);
  var passHash = validPassHash_(body.passHash);
  if (!validLogin_(login) || !passHash) return fail_('bad_credentials', 'Неверный ник или пароль.');

  var access = accessTable_();
  var rec = findRow_(access, function (r) { return normLogin_(r['login']) === login; });
  if (!rec) return fail_('bad_credentials', 'Неверный ник или пароль. Если пароля ещё нет — зарегистрируйся.');

  var lockUntil = rec.row['блокировка_до'];
  var lockDate = lockUntil instanceof Date ? lockUntil : new Date(str_(lockUntil));
  if (lockDate && !isNaN(lockDate.getTime()) && lockDate.getTime() > Date.now()) {
    return fail_('locked', 'Слишком много попыток. Подожди пару минут и попробуй снова.');
  }

  var salt = str_(rec.row['salt']);
  if (serverHash_(passHash, salt) !== str_(rec.row['pass_hash'])) {
    var fails = num_(rec.row['ошибок_входа']) + 1;
    var patch = { 'ошибок_входа': fails };
    if (fails >= LAVKA.MAX_FAILS) {
      patch['блокировка_до'] = new Date(Date.now() + LAVKA.LOCK_MINUTES * 60 * 1000);
      patch['ошибок_входа'] = 0;
    }
    updateRow_(access, rec.index, patch);
    return fail_('bad_credentials', 'Неверный ник или пароль.');
  }

  updateRow_(access, rec.index, { 'ошибок_входа': 0, 'блокировка_до': '' });
  var key = str_(rec.row['user_key']) || 'lp:' + login;
  var user = ensureUser_(key, str_(rec.row['ник']) || login, str_(rec.row['twitch_id']));
  var token = createSession_(key, 'password');
  return { ok: true, token: token, user: withOrders_(user, key) };
}

function me_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var orders = ordersOfKey_(key, 20);
  var user = shopUser_(found.rec.row);
  user.orders = orders;
  return { ok: true, user: user, orders: orders };
}

function withOrders_(user, key) {
  var copy = {};
  for (var k in user) if (user.hasOwnProperty(k)) copy[k] = user[k];
  copy.orders = ordersOfKey_(key, 20);
  return copy;
}

function logout_(body) {
  revokeSession_(body.token);
  return { ok: true };
}

function setPassword_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var newHash = validPassHash_(body.passHash);
  if (!newHash) return fail_('bad_password', 'Пароль не прошёл проверку формата.');
  var access = accessTable_();
  var rec = findRow_(access, function (r) { return str_(r['user_key']) === key; });
  if (!rec) return fail_('no_access', 'Пароль Лавки не привязан к этому аккаунту.');
  var salt = randomHex_(16);
  updateRow_(access, rec.index, { 'pass_hash': serverHash_(newHash, salt), 'salt': salt });
  return { ok: true };
}

// ─────────────────────────── заказы ───────────────────────────

function priceFor_(item, amount) {
  if (!item) return { pompons: 0, rubles: 0 };
  if (item.kind === 'meme') {
    var m = memPrice_();
    var n = Number(amount) || m.min;
    n = Math.max(m.min, Math.min(m.max, n));
    var t = (n - m.min) / (m.max - m.min || 1);
    return {
      amount: n,
      pompons: Math.round(m.pomponsMin + (m.pomponsMax - m.pomponsMin) * t),
      rubles: Math.round(m.rublesMin + (m.rublesMax - m.rublesMin) * t)
    };
  }
  return { pompons: num_(item.pompons), rubles: num_(item.rubles) };
}

function catalogItem_(id) {
  var items = catalogMine_();
  for (var i = 0; i < items.length; i++) if (items[i].id === id) return items[i];
  return null;
}

function createOrder_(body) {
  var item = catalogItem_(str_(body.itemId));
  if (!item) return fail_('bad_item', 'Такой награды нет в каталоге — обнови страницу.');
  var details = String(body.details || '').slice(0, 900);
  var payWith = String(body.payWith || 'pompons');
  if (item.free) payWith = 'free';
  if (payWith !== 'free' && payWith !== 'pompons' && payWith !== 'rubles') payWith = 'pompons';

  var key = '';
  var user = null;
  if (!item.free || body.token) {
    key = sessionKey_(body.token);
    if (!key && payWith !== 'free') return fail_('unauthorized', 'Войди, чтобы заказ подписался твоим ником.');
    if (key) {
      var found = findUserByKey_(key);
      user = found.rec ? userPublic_(found.rec.row) : null;
    }
  }
  if (payWith === 'pompons' && !user) return fail_('unauthorized', 'Войди, чтобы оплатить пумпонами.');

  var price = priceFor_(item, body.amount);
  if (item.free && !details) return fail_('no_details', 'Напиши идею в поле заказа.');

  // лимит «1 заказ в месяц» и подобные
  if (item.limit && user) {
    var limitOrders = ordersOfKey_(key, 200);
    var monthAgo = Date.now() - 30 * 24 * 60 * 60 * 1000;
    var used = limitOrders.filter(function (o) {
      if (o.id !== item.id) return false;
      if (/отмен/i.test(o.status)) return false;
      var d = o.date ? new Date(o.date).getTime() : 0;
      return !isNaN(d) && d > monthAgo;
    }).length;
    if (used >= 1) return fail_('limit_reached', 'Эта награда — не чаще одного раза в месяц. Попробуй позже ✦');
  }

  if (payWith === 'pompons' && user.balance < price.pompons) {
    return fail_('not_enough', 'Не хватает пумпонов: нужно ' + price.pompons + ', в кошельке ' + user.balance + '. Выбери оплату рублями.');
  }

  var code = randomCode_();
  var now = new Date();
  var priceLabel = payWith === 'pompons' ? price.pompons + ' ✦' : (payWith === 'rubles' ? price.rubles + ' ₽' : 'бесплатно');
  var twitchId = user && user.key.indexOf('tw:') === 0 ? user.key.slice(3) : '';
  var status = item.free ? 'принят' : (payWith === 'rubles' ? 'ждёт оплаты' : 'новый');

  var orders = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  appendByHeaders_(orders, {
    'id_заказа': code,
    'дата': now,
    'twitch_id': twitchId,
    'ник': user ? user.nick : 'гость',
    'id_товара': item.id,
    'название': item.name,
    'цена': priceLabel,
    'детали': details,
    'статус': status,
    'ответ_модератора': '',
    'дата_выполнения': ''
  });

  if (payWith === 'pompons' && user) {
    var found2 = findUserByKey_(key);
    var newBalance = num_(found2.rec.row['баланс']) - price.pompons;
    updateRow_(found2.table, found2.rec.index, {
      'баланс': newBalance,
      'всего_потрачено': num_(found2.rec.row['всего_потрачено']) + price.pompons
    });
    appendByHeaders_(readTable_('Транзакции', LAVKA.TRANSACTIONS_HEADERS), {
      'id': 'TX-' + code.slice(3),
      'дата': now,
      'twitch_id': twitchId,
      'ник': user.nick,
      'тип': 'списание',
      'монеты': -price.pompons,
      'причина': 'Заказ ' + code + ' · ' + item.name,
      'баланс_после': newBalance,
      'кто_выполнил': 'сайт'
    });
    user.balance = newBalance;
    user.spent = num_(found2.rec.row['всего_потрачено']) + price.pompons;
  }

  var notified = notifyTelegram_(orderMessage_(code, item, price, payWith, user ? user.nick : 'гость', details));

  var out = {
    ok: true,
    code: code,
    status: status,
    notified: notified,
    pompons: payWith === 'pompons' ? price.pompons : 0,
    rubles: payWith === 'rubles' ? price.rubles : 0,
    priceLabel: priceLabel
  };
  if (user) out.user = withOrders_(user, key);
  return out;
}

function orderMessage_(code, item, price, payWith, nick, details) {
  var sum = payWith === 'pompons' ? ('✦ ' + price.pompons) : (payWith === 'rubles' ? (price.rubles + ' ₽') : 'бесплатно');
  var lines = [
    '🌸 Новый заказ в Лавке Пумпон',
    'код: ' + code,
    'ник: ' + nick,
    'награда: ' + item.name,
    'оплата: ' + (payWith === 'pompons' ? 'пумпоны' : (payWith === 'rubles' ? 'рубли (ждёт перевода)' : 'бесплатно')) + ' · ' + sum
  ];
  if (details) lines.push('пожелание: ' + details);
  lines.push('время: ' + Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH:mm'));
  return lines.join('\n');
}

function notifyTelegram_(text) {
  if (!hasTelegram_()) return false;
  try {
    var url = 'https://api.telegram.org/bot' + prop_('TELEGRAM_BOT_TOKEN') + '/sendMessage';
    var res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        chat_id: prop_('TELEGRAM_CHAT_ID'),
        text: text,
        disable_web_page_preview: true
      })
    });
    var code = res.getResponseCode();
    if (code !== 200) console.error('Telegram ответил ' + code + ': ' + res.getContentText());
    return code === 200;
  } catch (err) {
    console.error('Telegram error:', err);
    return false;
  }
}

/** Хозяйке: узнать chat_id для Telegram. Запусти из редактора и смотри «Журнал выполнения». */
function telegramFindChat_() {
  if (!prop_('TELEGRAM_BOT_TOKEN')) {
    Logger.log('Сначала впиши TELEGRAM_BOT_TOKEN в Project Settings → Script Properties');
    return null;
  }
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('TELEGRAM_BOT_TOKEN') + '/getUpdates', {
    method: 'get',
    muteHttpExceptions: true
  });
  var text = res.getContentText();
  Logger.log(text);
  try {
    var data = JSON.parse(text);
    var ids = [];
    (data.result || []).forEach(function (upd) {
      var chat = (upd.message && upd.message.chat) || (upd.channel_post && upd.channel_post.chat);
      if (chat && ids.indexOf(String(chat.id)) === -1) ids.push(String(chat.id));
    });
    Logger.log('Найденные chat_id: ' + (ids.length ? ids.join(', ') : 'нет — напиши боту /start и повтори'));
    return ids;
  } catch (err) {
    Logger.log('Не разобрал ответ Telegram: ' + err);
    return null;
  }
}

/**
 * Хозяйке: узнать chat_id для Telegram (кнопка для списка функций — без подчёркивания в конце,
 * иначе Apps Script прячет её из списка). Перед запуском напиши боту /start.
 */
function telegramFindChat() {
  return telegramFindChat_();
}

/**
 * Хозяйке: одна кнопка «всё ли настроено». Выбери proverkaLavka в списке функций и нажми Run,
 * потом открой «Журнал выполнения» (внизу). Если Telegram ещё не настроен, функция попробует
 * сама узнать chat_id (напиши боту /start перед запуском).
 */
function proverkaLavka() {
  var out = [];
  var good = 0;
  var bad = 0;
  function say(ok, text) {
    out.push((ok ? '✅ ' : '❌ ') + text);
    if (ok) good++; else bad++;
  }
  function note(text) { out.push('   ' + text); }

  out.push('=== ПРОВЕРКА ЛАВКИ ===');

  // таблица
  try {
    var book = db_();
    var names = book.getSheets().map(function (sh) { return sh.getName(); });
    say(true, 'таблица на месте: «' + book.getName() + '»');
    ['Пользователи', 'Заказы', 'Транзакции', 'Каталог'].forEach(function (n) {
      var has = names.indexOf(n) !== -1;
      say(has, 'лист «' + n + '»' + (has ? '' : ' не найден — запусти setupLavka'));
    });
    if (names.indexOf('Черновики') === -1) note('лист «Черновики» появится сам при первом заказе');
    if (names.indexOf('Настройки') === -1) note('листа «Настройки» нет — работают цены по умолчанию, это нормально');
  } catch (err) {
    say(false, 'таблица не открылась: ' + err);
  }

  // каталог и цены
  try {
    var cat = catalogMine_();
    var priced = cat.filter(function (i) { return num_(i.pompons) > 0 || num_(i.rubles) > 0; });
    say(cat.length >= 13, 'в «Каталоге» наград: ' + cat.length + ', из них с ценой: ' + priced.length);
    var missing = [];
    SKU_ORDER.forEach(function (sku) {
      var found = cat.filter(function (i) { return str_(i.id) === sku; }).length > 0;
      if (!found) missing.push(sku);
    });
    say(missing.length === 0, missing.length
      ? 'в листе нет наград: ' + missing.join(', ') + ' — витрина возьмёт цену из своей копии'
      : 'все 13 наград из витрины есть в листе');
    var memes = cat.filter(function (i) { return i.kind === 'meme'; })[0];
    if (memes) {
      var m = memPrice_();
      say(true, 'мем-пакет: ' + m.min + '–' + m.max + ' шт., ' + m.pomponsMin + '–' + m.pomponsMax + ' ✦');
    }
  } catch (err) {
    say(false, 'каталог не прочитался: ' + err);
  }

  // заказы
  try {
    var ord = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
    var rows = ord.rows || [];
    var byStatus = {};
    rows.forEach(function (r) {
      var st = str_(r['статус']) || '(пусто)';
      byStatus[st] = (byStatus[st] || 0) + 1;
    });
    var parts = [];
    Object.keys(byStatus).forEach(function (k) { parts.push(k + ': ' + byStatus[k]); });
    say(true, 'в «Заказах» строк: ' + rows.length + (parts.length ? ' (' + parts.join(', ') + ')' : ''));
  } catch (err) {
    say(false, '«Заказы» не прочитались: ' + err);
  }

  // Twitch
  say(hasTwitch_(), hasTwitch_()
    ? 'Twitch: ключи на месте, вход работает'
    : 'Twitch: нет TWITCH_CLIENT_ID или TWITCH_CLIENT_SECRET — вход через Twitch не заработает');
  note('адреса возврата: ' + allowedRedirects_().join(', '));

  // Telegram
  var token = prop_('TELEGRAM_BOT_TOKEN');
  var chat = prop_('TELEGRAM_CHAT_ID');
  if (!token) {
    say(false, 'Telegram: нет TELEGRAM_BOT_TOKEN — добавь в Project Settings → Script Properties');
  } else if (!chat) {
    note('TELEGRAM_CHAT_ID пока нет — ищу сам…');
    var found = [];
    try {
      var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/getUpdates', {
        method: 'get', muteHttpExceptions: true
      });
      var data = JSON.parse(res.getContentText());
      if (data.ok === false) {
        say(false, 'Telegram не принял токен: ' + (data.description || 'проверь TELEGRAM_BOT_TOKEN'));
      }
      (data.result || []).forEach(function (upd) {
        var c = (upd.message && upd.message.chat) || (upd.channel_post && upd.channel_post.chat);
        if (c && found.map(function (x) { return String(x.id); }).indexOf(String(c.id)) === -1) found.push(c);
      });
    } catch (err) {
      say(false, 'не получилось спросить Telegram: ' + err);
    }
    if (found.length === 1) {
      PropertiesService.getScriptProperties().setProperty('TELEGRAM_CHAT_ID', String(found[0].id));
      chat = String(found[0].id);
      say(true, 'нашла чат: ' + (found[0].title || found[0].username || found[0].first_name || chat) + ' (id ' + chat + ') — записала в настройки');
    } else if (found.length > 1) {
      say(false, 'нашла несколько чатов — впиши нужный TELEGRAM_CHAT_ID вручную: ' +
        found.map(function (c) { return (c.title || c.username || c.first_name) + ' = ' + c.id; }).join(' | '));
    } else {
      say(false, 'Telegram: боту ещё никто не писал. Открой бота в Telegram, нажми «Запустить» (/start) и запусти проверку снова');
    }
  }

  if (token && chat) {
    var sent = notifyTelegram_('✅ Лавка на связи. Это тестовое сообщение — заказы будут приходить сюда.');
    say(sent, sent ? 'Telegram: тестовое сообщение отправлено, проверь чат' : 'Telegram: сообщение не ушло — чаще всего бот не добавлен в этот чат');
  }

  out.push('ИТОГ: ' + good + ' ✅, ' + bad + ' ❌');
  if (bad) out.push('Что делать — см. строки с ❌ выше, или напиши мне в чат.');
  var text = out.join('\n');
  Logger.log(text);
  return text;
}

/** Хозяйке: отметить заказ выполненным. Запускать из редактора: markOrderDone('LP-XXXX', 'готово') */
function markOrderDone(code, comment) {
  var t = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  var rec = findRow_(t, function (r) { return str_(r['id_заказа']) === String(code || '').trim(); });
  if (!rec) {
    Logger.log('Заказ не найден: ' + code);
    return null;
  }
  updateRow_(t, rec.index, {
    'статус': 'выполнен',
    'ответ_модератора': comment || '',
    'дата_выполнения': new Date()
  });
  Logger.log('Заказ ' + code + ' отмечен выполненным');
  return true;
}

/** Хозяйке: отменить заказ и вернуть пумпоны. markOrderCancelled('LP-XXXX', 'причина') */
function markOrderCancelled(code, reason) {
  var t = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  var rec = findRow_(t, function (r) { return str_(r['id_заказа']) === String(code || '').trim(); });
  if (!rec) {
    Logger.log('Заказ не найден: ' + code);
    return null;
  }
  var priceText = str_(rec.row['цена']);
  updateRow_(t, rec.index, { 'статус': 'отменён', 'ответ_модератора': reason || '' });
  var pompons = num_(priceText.replace(/[^0-9]/g, ''));
  if (/✦/.test(priceText) && pompons > 0) {
    var tw = str_(rec.row['twitch_id']);
    var nick = str_(rec.row['ник']);
    var key = tw ? 'tw:' + tw : 'lp:' + normLogin_(nick);
    var found = findUserByKey_(key);
    if (found.rec) {
      var newBalance = num_(found.rec.row['баланс']) + pompons;
      updateRow_(found.table, found.rec.index, { 'баланс': newBalance });
      appendByHeaders_(readTable_('Транзакции', LAVKA.TRANSACTIONS_HEADERS), {
        'id': 'TX-' + String(code).replace('LP-', 'R'),
        'дата': new Date(),
        'twitch_id': tw,
        'ник': nick,
        'тип': 'возврат',
        'монеты': pompons,
        'причина': 'Отмена заказа ' + code,
        'баланс_после': newBalance,
        'кто_выполнил': 'хозяйка'
      });
    }
  }
  Logger.log('Заказ ' + code + ' отменён');
  return true;
}


// ═══════════════════════════════════════════════════════════════════════════
//  API для новой витрины «Лавка Пумпон» (index.html от 17.12)
//  Протокол: черновик → подтверждение (пумпоны), резерв → оповещение (рубли).
// ═══════════════════════════════════════════════════════════════════════════

var SKU_ORDER = ['minitarot', 'movie', 'anime', 'hentai', 'game', 'boosty', 'souls',
  'tarot', 'idea', 'stream12', 'chibi', 'bigtarot', 'vsrato'];

var RUB_OPEN = 'ожидает оплаты';
var RUB_SENT = 'ожидает проверки · уведомление отправлено';
var RUB_NOTSENT = 'ожидает проверки · уведомление не отправлено';

/** Каталог в том виде, в каком его ждёт новая витрина: 13 позиций без мем-пакета. */
function shopPrices_() {
  var mine = catalogMine_();
  var byId = {};
  mine.forEach(function (it) { byId[it.id] = it; });
  var items = [];
  SKU_ORDER.forEach(function (sku) {
    var it = byId[sku];
    if (!it) return;
    items.push({
      sku: sku,
      pP: Math.max(0, Math.round(num_(it.pompons))),
      pR: Math.max(0, Math.round(num_(it.rubles))),
      available: it.available !== false
    });
  });
  return items;
}

function shopCatalog_() {
  return {
    ok: true,
    items: shopPrices_(),
    availabilityReady: true,
    memeAvailable: true,
    meme: memPrice_(),
    mine: catalogMine_(),
    time: new Date().toISOString()
  };
}

/** Данные награды из листа «Каталог» (включая мем-пакет, у которого цена плавающая). */
function skuMeta_(sku) {
  var items = catalogMine_();
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    if (it.id !== sku) continue;
    return { sku: sku, name: it.name, pP: num_(it.pompons), pR: num_(it.rubles), meme: it.kind === 'meme', limit: it.limit || '', available: it.available !== false };
  }
  return null;
}

function shopItem_(sku) {
  var items = shopPrices_();
  for (var i = 0; i < items.length; i++) if (items[i].sku === sku) return items[i];
  return null;
}

function shopUser_(row) {
  var u = userPublic_(row);
  return {
    nick: u.nick,
    login: normLogin_(str_(row['ник']) || u.nick),
    twitchId: str_(row['twitch_id']),
    balance: num_(u.balance),
    earned: num_(u.earned),
    spent: num_(u.spent),
    isAdmin: isAdminUser_(row),
    auth: 'twitch',
    orders: u.orders || []
  };
}

// ─────────────────────────── черновики (пумпоны) ───────────────────────────

function draftsTable_() {
  return ensureHeaders_(readTable_('Черновики', LAVKA.DRAFTS_HEADERS), LAVKA.DRAFTS_HEADERS);
}

function draftOf_(table, requestId) {
  return findRow_(table, function (r) { return str_(r['request_id']) === requestId; });
}

function openDraftOf_(table, key) {
  return findRow_(table, function (r) {
    return str_(r['user_key']) === key && str_(r['state']) === 'открыт';
  });
}

function draftOut_(row) {
  return {
    requestId: str_(row['request_id']),
    sku: str_(row['sku']),
    expectedPrice: num_(row['expected_price']),
    memes: num_(row['memes']),
    details: str_(row['details']),
    state: str_(row['state']),
    submitted: str_(row['submitted']) === 'да' || row['submitted'] === true,
    generation: num_(row['generation'])
  };
}

function pumponGeneration_(table, key) {
  var n = 0;
  table.rows.forEach(function (r) { if (str_(r.row['user_key']) === key) n++; });
  return n;
}

function pumponDraftCurrent_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var table = draftsTable_();
  var open = openDraftOf_(table, key);
  return {
    ok: true,
    draft: open ? draftOut_(open.row) : null,
    generation: pumponGeneration_(table, key),
    pumponOrdersReady: true
  };
}

function pumponDraftPrepare_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var user = shopUser_(found.rec.row);

  var requestId = str_(body.requestId);
  if (!/^[a-f0-9]{32}$/.test(requestId)) return fail_('bad_request', 'Обнови страницу и попробуй снова.');
  var table = draftsTable_();

  var same = draftOf_(table, requestId);
  if (same) return { ok: true, draft: draftOut_(same.row) };

  var open = openDraftOf_(table, key);
  if (open) return fail_('draft_exists', 'У тебя уже есть подготовленный заказ — проверь его в профиле.');

  var generation = num_(body.generation);
  if (generation !== pumponGeneration_(table, key)) {
    return fail_('draft_stale', 'Заказ устарел — обнови профиль и оформи заново.');
  }

  var meta = skuMeta_(str_(body.sku));
  if (!meta) return fail_('bad_item', 'Такой награды нет в каталоге — обнови страницу.');
  if (meta.sku === 'idea') return fail_('bad_item', 'Идея отправляется бесплатно, отдельной кнопкой.');
  if (meta.available === false) return fail_('unavailable', 'Эту награду хозяйка временно приостановила.');

  var price = meta.pP;
  var memes = 0;
  var details = cleanText_(body.details, 300);
  if (meta.meme) {
    memes = Math.round(num_(body.memes));
    var m = memPrice_();
    if (memes < m.min || memes > m.max || memes % m.step !== 0) {
      return fail_('bad_request', 'Выбери от ' + m.min + ' до ' + m.max + ' мемов, шаг ' + m.step + '.');
    }
    price = memePriceFor_(memes);
  }
  if (!(price > 0)) return fail_('bad_item', 'У этой награды нет цены в пумпонах.');

  var expected = num_(body.expectedPrice);
  if (expected !== price) {
    return fail_('price_changed', 'Цена изменилась: сейчас ✦ ' + price + '. Обнови окно заказа.');
  }

  // лимиты («Всратусик — 1 заказ в месяц» и подобные)
  if (meta.limit && limitUsed_(key, meta.sku)) {
    return fail_('limit_reached', 'Эта награда — не чаще одного раза в месяц. Попробуй позже ✦');
  }
  if (user.balance < price) {
    return fail_('not_enough', 'Не хватает ✦ ' + (price - user.balance) + ' пумпонов.');
  }

  var now = new Date();
  var row = {
    'request_id': requestId,
    'user_key': key,
    'twitch_id': user.twitchId,
    'ник': user.nick,
    'sku': meta.sku,
    'expected_price': price,
    'memes': memes,
    'details': details,
    'contact': cleanText_(body.contact, 50),
    'state': 'открыт',
    'submitted': 'нет',
    'generation': generation,
    'создано': now,
    'обновлено': now
  };
  appendByHeaders_(table, row);
  return { ok: true, draft: draftOut_(row) };
}

function pumponDraftSubmit_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var requestId = str_(body.requestId);
  var table = draftsTable_();
  var rec = draftOf_(table, requestId);
  if (!rec) return fail_('draft_missing', 'Черновик не найден — проверь заказ в профиле.');
  if (str_(rec.row['user_key']) !== key) return fail_('unauthorized', 'Это чужой заказ.');
  var draft = draftOut_(rec.row);
  if (draft.submitted || draft.state === 'завершён') {
    var f0 = findUserByKey_(key);
    return { ok: true, id: requestId, balance: num_(f0.rec ? f0.rec.row['баланс'] : 0), draft: draft, already: true };
  }
  if (draft.state !== 'открыт') return fail_('draft_closed', 'Черновик уже закрыт.');

  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var user = shopUser_(found.rec.row);
  var price = draft.expectedPrice;
  if (user.balance < price) return fail_('not_enough', 'Не хватает ✦ ' + (price - user.balance) + ' пумпонов.');

  var meta = skuMeta_(draft.sku);
  if (!meta) return fail_('bad_item', 'Такой награды больше нет в каталоге — напиши хозяйке.');
  var name = meta.name;
  var now = new Date();
  var orderId = 'LP-' + randomHex_(6).toUpperCase();
  var orderTable = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  appendByHeaders_(orderTable, {
    'id_заказа': orderId,
    'дата': now,
    'twitch_id': user.twitchId,
    'ник': user.nick,
    'id_товара': draft.sku,
    'название': name + (draft.memes ? ' · ' + draft.memes + ' шт.' : ''),
    'цена': '✦ ' + price,
    'детали': draft.details,
    'статус': 'новый',
    'ответ_модератора': '',
    'дата_выполнения': ''
  });

  var newBalance = user.balance - price;
  updateRow_(found.table, found.rec.index, {
    'баланс': newBalance,
    'всего_потрачено': num_(found.rec.row['всего_потрачено']) + price
  });
  appendByHeaders_(readTable_('Транзакции', LAVKA.TRANSACTIONS_HEADERS), {
    'id': 'TX-' + orderId.slice(3),
    'дата': now,
    'twitch_id': user.twitchId,
    'ник': user.nick,
    'тип': 'списание',
    'монеты': -price,
    'причина': 'Заказ ' + orderId + ' · ' + name,
    'баланс_после': newBalance,
    'кто_выполнил': 'сайт'
  });

  updateRow_(table, rec.index, { 'state': 'завершён', 'submitted': 'да', 'обновлено': now });

  notifyTelegram_([
    '✦ Новый заказ за пумпоны',
    'код: ' + orderId,
    'ник: ' + user.nick,
    'награда: ' + name + (draft.memes ? ' · ' + draft.memes + ' шт.' : ''),
    'оплата: ✦ ' + price + ' (остаток ✦ ' + newBalance + ')',
    '',
    draft.details ? '💬 Что просят:\n«' + draft.details + '»' : '💬 Пожелание: не указано',
    draft.contact ? 'Telegram зрителя: @' + str_(draft.contact).replace(/^@/, '') : 'Telegram зрителя: не указан',
    '',
    'черновик: ' + requestId
  ].join('\n'));

  return { ok: true, id: requestId, orderId: orderId, balance: newBalance, draft: { requestId: requestId, state: 'завершён', submitted: true, expectedPrice: price, sku: draft.sku, memes: draft.memes, details: draft.details } };
}

function pumponDraftResolve_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var table = draftsTable_();
  var rec = draftOf_(table, str_(body.requestId));
  if (!rec) return fail_('draft_missing', 'Черновик не найден.');
  if (str_(rec.row['user_key']) !== key) return fail_('unauthorized', 'Это чужой заказ.');
  var draft = draftOut_(rec.row);
  var type = str_(body.type) || 'cancel';
  if (type === 'ack') {
    if (!draft.submitted) return fail_('bad_request', 'Этот черновик не был подтверждён.');
    return { ok: true, state: 'завершён' };
  }
  if (draft.submitted) return fail_('draft_submitted', 'Заказ уже принят — отменить его может только хозяйка.');
  updateRow_(table, rec.index, { 'state': 'отменён', 'обновлено': new Date() });
  return { ok: true, state: 'отменён' };
}

// ─────────────────────────── заказы за рубли ───────────────────────────

function rubPriceFor_(sku, memes) {
  var meta = skuMeta_(sku);
  if (!meta) return null;
  if (meta.available === false) return null;
  if (meta.meme) {
    var m = memPrice_();
    var n = Math.round(num_(memes));
    if (n < m.min || n > m.max || n % m.step !== 0) return null;
    return { rubles: memePriceFor_(n, true), amount: n, name: meta.name };
  }
  return { rubles: meta.pR, amount: 0, name: meta.name };
}

function rubOrderOf_(requestId) {
  var table = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  var rec = findRow_(table, function (r) { return str_(r['id_заказа']) === requestId; });
  return { table: table, rec: rec };
}

function rubReserve_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Войди через Twitch, чтобы подготовить заказ.');
  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var user = shopUser_(found.rec.row);

  var requestId = str_(body.requestId);
  if (!/^LP-[a-f0-9]{24}$/.test(requestId)) return fail_('bad_request', 'Не удалось создать номер заказа. Обнови страницу.');
  var sku = str_(body.sku);
  if (sku === 'idea') return fail_('bad_item', 'Идея отправляется бесплатно.');

  var pricing = rubPriceFor_(sku, body.memes);
  if (!pricing) return fail_('bad_request', 'Такой награды нет в каталоге или неверное количество мемов.');
  if (!(pricing.rubles > 0)) return fail_('bad_item', 'У этой награды нет цены в рублях.');

  var existing = rubOrderOf_(requestId);
  if (existing.rec) {
    if (str_(existing.rec.row['twitch_id']) !== user.twitchId) return fail_('unauthorized', 'Это чужой заказ.');
    return { ok: true, id: requestId, price: pricing.rubles, status: str_(existing.rec.row['статус']) };
  }

  var expected = num_(body.expectedPrice);
  if (expected !== pricing.rubles) {
    return fail_('price_changed', 'Цена изменилась: сейчас ' + pricing.rubles + ' ₽. Обнови окно заказа.');
  }

  var limit = limitOf_(sku);
  if (limit && limitUsed_(key, sku)) {
    return fail_('limit_reached', 'Эта награда — не чаще одного раза в месяц. Попробуй позже ✦');
  }

  var details = cleanText_(body.details, 300);
  var contact = cleanText_(body.contact, 50);
  appendByHeaders_(existing.table, {
    'id_заказа': requestId,
    'дата': new Date(),
    'twitch_id': user.twitchId,
    'ник': user.nick,
    'id_товара': sku,
    'название': pricing.name + (pricing.amount ? ' · ' + pricing.amount + ' шт.' : ''),
    'цена': pricing.rubles + ' ₽',
    'детали': details + (contact ? (details ? ' · ' : '') + 'Telegram: ' + contact : ''),
    'статус': RUB_OPEN,
    'ответ_модератора': '',
    'дата_выполнения': ''
  });
  return { ok: true, id: requestId, price: pricing.rubles, status: RUB_OPEN };
}

function rubNotify_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var user = shopUser_(found.rec.row);
  var requestId = str_(body.requestId);
  var order = rubOrderOf_(requestId);
  if (!order.rec) return fail_('order_missing', 'Заказ не найден — проверь список в профиле.');
  if (str_(order.rec.row['twitch_id']) !== user.twitchId) return fail_('unauthorized', 'Это чужой заказ.');

  var status = str_(order.rec.row['статус']);
  if (status === RUB_SENT || /^оплачен|выполнен/i.test(status)) {
    return { ok: true, id: requestId, status: status, already: true };
  }
  if (status !== RUB_OPEN && status !== RUB_NOTSENT) {
    return fail_('order_closed', 'Этот заказ уже закрыт.');
  }

  var rubDetails = str_(order.rec.row['детали']);
  var sent = notifyTelegram_([
    '💰 Зритель сообщил об оплате',
    'код: ' + requestId,
    'ник: ' + user.nick,
    'награда: ' + str_(order.rec.row['название']),
    'сумма: ' + str_(order.rec.row['цена']),
    '',
    rubDetails ? '💬 Что просят:\n«' + rubDetails + '»' : '💬 Пожелание: не указано',
    '',
    'Проверь перевод в Ozon и отметь заказ в админке или через markOrderDone(\'' + requestId + '\')'
  ].join('\n'));
  var next = sent ? RUB_SENT : RUB_NOTSENT;
  updateRow_(order.table, order.rec.index, { 'статус': next });
  return { ok: true, id: requestId, status: next, notified: sent };
}

function rubPending_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Сессия истекла — войди заново.');
  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var twitchId = str_(found.rec.row['twitch_id']);
  var nick = normLogin_(str_(found.rec.row['ник']));
  var table = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  var out = [];
  table.rows.forEach(function (r) {
    var o = r.row;
    var id = str_(o['id_заказа']);
    if (!/^LP-[a-f0-9]{24}$/.test(id)) return;
    var status = str_(o['статус']);
    if (status !== RUB_OPEN && status !== RUB_NOTSENT) return;
    var owner = twitchId ? str_(o['twitch_id']) === twitchId : normLogin_(str_(o['ник'])) === nick;
    if (!owner) return;
    out.push({ id: id, title: str_(o['название']), price: str_(o['цена']), date: o['дата'], status: status });
  });
  return { ok: true, orders: out.slice(-50).reverse(), hasMore: out.length > 50 };
}

// ─────────────────────────── идеи ───────────────────────────

function ideaSubmit_(body) {
  var key = sessionKey_(body.token);
  if (!key) return fail_('unauthorized', 'Войди через Twitch, чтобы отправить идею.');
  var found = findUserByKey_(key);
  if (!found.rec) return fail_('unauthorized', 'Профиль не найден.');
  var user = shopUser_(found.rec.row);
  var requestId = str_(body.requestId);
  if (!/^LI-[a-f0-9]{24}$/.test(requestId)) return fail_('bad_request', 'Не удалось создать номер идеи. Обнови страницу.');
  var details = cleanText_(body.details, 300);
  if (!details) return fail_('bad_request', 'Напиши свою идею ✨');

  var order = rubOrderOf_(requestId);
  if (order.rec) return { ok: true, id: requestId, already: true };

  var contact = cleanText_(body.contact, 50);
  appendByHeaders_(order.table, {
    'id_заказа': requestId,
    'дата': new Date(),
    'twitch_id': user.twitchId,
    'ник': user.nick,
    'id_товара': 'idea',
    'название': 'Идея от зрителя',
    'цена': '0',
    'детали': details + (contact ? ' · Telegram: ' + contact : ''),
    'статус': 'идея · новая',
    'ответ_модератора': '',
    'дата_выполнения': ''
  });
  notifyTelegram_('💡 Новая идея от ' + user.nick + '\n' + details +
    (contact ? '\nTelegram: @' + contact.replace(/^@/, '') : '') + '\n#' + requestId);
  return { ok: true, id: requestId };
}

// ─────────────────────────── общие мелочи ───────────────────────────

function cleanText_(v, max) {
  return String(v == null ? '' : v).replace(/[\x00-\x1f\x7f]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max || 300);
}

function itemName_(sku) {
  var mine = catalogMine_();
  for (var i = 0; i < mine.length; i++) if (mine[i].id === sku) return mine[i].name;
  return sku;
}

function limitOf_(sku) {
  var mine = catalogMine_();
  for (var i = 0; i < mine.length; i++) if (mine[i].id === sku) return mine[i].limit || '';
  return '';
}

/** Уже заказывал эту награду за последние 30 дней? */
function limitUsed_(key, sku) {
  var found = findUserByKey_(key);
  if (!found.rec) return false;
  var twitchId = str_(found.rec.row['twitch_id']);
  var nick = normLogin_(str_(found.rec.row['ник']));
  var table = readTable_('Заказы', LAVKA.ORDERS_HEADERS);
  var monthAgo = Date.now() - 30 * 24 * 60 * 60 * 1000;
  return table.rows.some(function (r) {
    var o = r.row;
    if (str_(o['id_товара']) !== sku) return false;
    if (/отмен|идея/i.test(str_(o['статус']))) return false;
    var owner = twitchId ? str_(o['twitch_id']) === twitchId : normLogin_(str_(o['ник'])) === nick;
    if (!owner) return false;
    var d = new Date(o['дата']).getTime();
    return !isNaN(d) && d > monthAgo;
  });
}

/** Цена мем-пакета в пумпонах (rubles=false) или рублях (rubles=true). */
function memePriceFor_(n, rubles) {
  var m = memPrice_();
  var t = (n - m.min) / (m.max - m.min || 1);
  var from = rubles ? m.rublesMin : m.pomponsMin;
  var to = rubles ? m.rublesMax : m.pomponsMax;
  return Math.round(from + (to - from) * t);
}

// ─────────────────────────── Twitch OAuth ───────────────────────────


// ─────────────────────────── админка ───────────────────────────
// Действия доступны только twitch_id из ADMIN_TWITCH_IDS (или «админы» в листе «Настройки»).

var ADMIN_HEADERS = ['дата', 'кто', 'twitch_id', 'вид', 'объект', 'описание', 'статус', 'request_id'];

function adminIds_() {
  var raw = str_(prop_('ADMIN_TWITCH_IDS'));
  if (!raw) raw = str_(settings_()['админы']);
  if (!raw) raw = '114177183';
  return raw.split(/[,\s;]+/).map(function (x) { return str_(x); }).filter(function (x) { return !!x; });
}

// админов можно задать и по twitch_id («админы»), и по нику («админы_логины»)
function adminLogins_() {
  var raw = str_(prop_('ADMIN_TWITCH_LOGINS'));
  if (!raw) raw = str_(settings_()['админы_логины']);
  if (!raw) raw = 'yammytanuki';
  return raw.split(/[,\s;]+/).map(normLogin_).filter(function (x) { return !!x; });
}

function isAdminTwitch_(id) {
  var sid = str_(id);
  return !!sid && adminIds_().indexOf(sid) !== -1;
}

function isAdminUser_(row) {
  if (isAdminTwitch_(str_(row['twitch_id']))) return true;
  var login = normLogin_(str_(row['ник']));
  return !!login && adminLogins_().indexOf(login) !== -1;
}

function journalTable_() { return readTable_('Журнал', ADMIN_HEADERS); }

function bustCatalog_() {
  try { CacheService.getScriptCache().removeAll(['lavka_catalog_v1', 'lavka_settings_v1']); } catch (e) {}
}

function journalHas_(requestId) {
  if (!requestId) return false;
  var t = journalTable_();
  for (var i = 0; i < t.rows.length; i++) {
    if (str_(t.rows[i].row['request_id']) === requestId) return true;
  }
  return false;
}

function journalLog_(user, kind, target, description, status, requestId) {
  try {
    ensureSheet_('Журнал', ADMIN_HEADERS);   // иначе первая запись попадёт в строку заголовков
    appendByHeaders_(journalTable_(), {
      'дата': new Date(),
      'кто': user.nick,
      'twitch_id': user.twitchId,
      'вид': kind,
      'объект': target,
      'описание': description,
      'статус': status,
      'request_id': requestId
    });
  } catch (err) {
    console.error('Журнал: ' + err);
  }
}

function adminSession_(body) {
  var key = sessionKey_(body.token);
  if (!key) return { fail: fail_('unauthorized', 'Сессия истекла — войди заново.') };
  var found = findUserByKey_(key);
  if (!found.rec) return { fail: fail_('unauthorized', 'Профиль не найден.') };
  var user = shopUser_(found.rec.row);
  if (!user.isAdmin) return { fail: fail_('forbidden', 'Этот раздел — только для хозяйки лавки.') };
  return { key: key, table: found.table, rec: found.rec, user: user };
}

function ordersRows_() { return readTable_('Заказы', LAVKA.ORDERS_HEADERS); }

function orderOut_(r) {
  return {
    id: str_(r['id_заказа']),
    title: str_(r['название']),
    price: str_(r['цена']),
    nick: str_(r['ник']),
    status: str_(r['статус']),
    details: str_(r['детали']),
    twitchId: str_(r['twitch_id']),
    date: r['дата']
  };
}

function catalogRowBySku_(sku) {
  var table = readTable_('Каталог', LAVKA.CATALOG_HEADERS);
  var rec = null;
  table.rows.forEach(function (r) {
    if (!rec && str_(r.row['id']) === sku) rec = { index: r.index || (table.rows.indexOf(r) + 2), row: r.row };
  });
  return { table: table, rec: rec };
}

function adminDashboard_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var items = catalogMine_().map(function (it) {
    return {
      id: it.id,
      name: it.name,
      pumpons: Math.round(num_(it.pompons)),
      rubles: Math.round(num_(it.rubles)),
      available: it.available !== false
    };
  });
  var rows = ordersRows_().rows.map(function (x) { return x.row; });
  var orders = rows.slice(Math.max(0, rows.length - 100)).reverse().map(orderOut_);
  return {
    ok: true,
    items: items,
    orders: orders,
    priceEditsReady: true,
    availabilityEditsReady: true,
    pendingPrice: null,
    pendingOther: false,
    rubAdminReady: true,
    rubAdminPending: [],
    ideaAdminReady: true,
    ideaAdminPending: [],
    pumponOrdersReady: true
  };
}

function adminSetPrice_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var requestId = str_(body.requestId);
  if (journalHas_(requestId)) return { ok: true, already: true };
  var sku = str_(body.sku);
  var found = catalogRowBySku_(sku);
  if (!found.rec) return fail_('bad_item', 'Такой награды нет в «Каталоге».');
  var curP = Math.round(num_(found.rec.row['Пумпоны']));
  var curR = Math.round(num_(found.rec.row['Рубли']));
  if (curP !== Math.round(num_(body.oldP)) || curR !== Math.round(num_(body.oldR))) {
    return fail_('price_changed', 'Цены уже изменились — обнови панель.');
  }
  var newP = Math.round(num_(body.newP));
  var newR = Math.round(num_(body.newR));
  if (!(newP > 0) || !(newR > 0) || newP > 10000000 || newR > 10000000) {
    return fail_('bad_request', 'Цены — целые числа от 1 до 10 000 000.');
  }
  updateRow_(found.table, found.rec.index, { 'Пумпоны': newP, 'Рубли': newR });
  bustCatalog_();
  journalLog_(a.user, 'цена', sku, '✦ ' + curP + ' → ' + newP + ' · ' + curR + ' → ' + newR + ' ₽', 'применено', requestId);
  return { ok: true, sku: sku, pumpons: newP, rubles: newR };
}

function adminSetAvailability_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var requestId = str_(body.requestId);
  if (journalHas_(requestId)) return { ok: true, already: true };
  var sku = str_(body.sku);
  var found = catalogRowBySku_(sku);
  if (!found.rec) return fail_('bad_item', 'Такой награды нет в «Каталоге».');
  var cur = !/^(нет|no|false|0|скрыт|скрыта|пауза)$/i.test(str_(found.rec.row['Доступна']));
  if (cur !== (body.expected === true || body.expected === 'true')) {
    return fail_('order_changed', 'Доступность уже изменилась — обнови панель.');
  }
  var want = body.available === true || body.available === 'true';
  ensureHeaders_(found.table, ['Доступна']);
  updateRow_(found.table, found.rec.index, { 'Доступна': want ? 'да' : 'нет' });
  bustCatalog_();
  journalLog_(a.user, 'доступность', sku, want ? 'снова открыта' : 'приостановлена', 'применено', requestId);
  return { ok: true, sku: sku, available: want };
}

function adminPumponOrders_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var out = [];
  ordersRows_().rows.forEach(function (x) {
    var r = x.row;
    if (!/^LP-[0-9A-Fa-f]{12}$/.test(str_(r['id_заказа']))) return;
    out.push(orderOut_(r));
  });
  out.reverse();
  return { ok: true, orders: out.slice(0, 100) };
}

function refundPompons_(orderRow, user, orderId, actor) {
  var price = Math.round(num_(str_(orderRow['цена']).replace(/[^0-9]/g, '')));
  if (!(price > 0)) return;
  var found = findUserByKey_('tw:' + str_(orderRow['twitch_id']));
  if (!found.rec) return;
  var balance = num_(found.rec.row['баланс']) + price;
  updateRow_(found.table, found.rec.index, {
    'баланс': balance,
    'всего_потрачено': Math.max(0, num_(found.rec.row['всего_потрачено']) - price)
  });
  appendByHeaders_(readTable_('Транзакции', LAVKA.TRANSACTIONS_HEADERS), {
    'id': 'TX-R' + orderId.slice(3).slice(0, 10),
    'дата': new Date(),
    'twitch_id': str_(orderRow['twitch_id']),
    'ник': str_(orderRow['ник']),
    'тип': 'возврат',
    'монеты': price,
    'причина': 'Отклонён заказ ' + orderId,
    'баланс_после': balance,
    'кто_выполнил': actor.nick
  });
}

function adminPumponTransition_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var type = str_(body.type);
  if (['accept', 'complete', 'reject'].indexOf(type) === -1) return fail_('bad_request', 'Неизвестное действие.');
  var orderId = str_(body.orderId);
  var requestId = str_(body.requestId);
  var table = ordersRows_();
  var rec = null;
  table.rows.forEach(function (x) { if (!rec && str_(x.row['id_заказа']) === orderId) rec = x; });
  if (!rec) return fail_('order_missing', 'Заказ не найден.');
  if (journalHas_(requestId)) return { ok: true, already: true, status: str_(rec.row['статус']) };
  var status = str_(rec.row['статус']);
  if (str_(body.expectedStatus) && status !== str_(body.expectedStatus)) {
    return fail_('order_changed', 'Статус заказа уже изменился — обнови список.');
  }
  var now = new Date();
  var patch = {};
  if (type === 'accept') {
    if (status !== 'новый') return fail_('order_changed', 'Принять можно только новый заказ.');
    patch['статус'] = 'принят';
  } else if (type === 'complete') {
    if (status !== 'принят' && status !== 'новый') return fail_('order_changed', 'Этот заказ уже закрыт.');
    patch['статус'] = 'выполнен';
    patch['дата_выполнения'] = now;
  } else {
    if (status === 'выполнен' || status === 'отклонён') return fail_('order_changed', 'Этот заказ уже закрыт.');
    patch['статус'] = 'отклонён';
    refundPompons_(rec.row, a.user, orderId, a.user);
  }
  updateRow_(table, rec.index, patch);
  journalLog_(a.user, 'заказ ✦', orderId, str_(rec.row['название']) + ' · ' + str_(rec.row['цена']), patch['статус'], requestId);
  return { ok: true, status: patch['статус'], orderId: orderId };
}

function adminRubTransition_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var type = str_(body.type);
  if (['accept', 'complete', 'reject'].indexOf(type) === -1) return fail_('bad_request', 'Неизвестное действие.');
  var orderId = str_(body.orderId);
  var requestId = str_(body.requestId);
  var table = ordersRows_();
  var rec = null;
  table.rows.forEach(function (x) { if (!rec && str_(x.row['id_заказа']) === orderId) rec = x; });
  if (!rec) return fail_('order_missing', 'Заказ не найден.');
  if (journalHas_(requestId)) return { ok: true, already: true, status: str_(rec.row['статус']) };
  var status = str_(rec.row['статус']);
  if (str_(body.expectedStatus) && status !== str_(body.expectedStatus)) {
    return fail_('order_changed', 'Статус заказа уже изменился — обнови панель.');
  }
  var now = new Date();
  var patch = {};
  if (type === 'accept') {
    if (status !== RUB_SENT && status !== RUB_NOTSENT) return fail_('order_changed', 'Принять можно только заказ, о котором сообщил зритель.');
    patch['статус'] = 'принят · оплата проверена';
  } else if (type === 'complete') {
    if (status !== 'принят · оплата проверена') return fail_('order_changed', 'Сначала прими оплату.');
    patch['статус'] = 'выполнен';
    patch['дата_выполнения'] = now;
  } else {
    if (status === 'выполнен' || status === 'отклонён') return fail_('order_changed', 'Этот заказ уже закрыт.');
    patch['статус'] = 'отклонён';
  }
  updateRow_(table, rec.index, patch);
  journalLog_(a.user, 'заказ ₽', orderId, str_(rec.row['название']) + ' · ' + str_(rec.row['цена']), patch['статус'], requestId);
  return { ok: true, status: patch['статус'], orderId: orderId };
}

function adminIdeaTransition_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var type = str_(body.type);
  if (['accept', 'complete', 'reject'].indexOf(type) === -1) return fail_('bad_request', 'Неизвестное действие.');
  var orderId = str_(body.orderId);
  var requestId = str_(body.requestId);
  var table = ordersRows_();
  var rec = null;
  table.rows.forEach(function (x) { if (!rec && str_(x.row['id_заказа']) === orderId) rec = x; });
  if (!rec) return fail_('order_missing', 'Идея не найдена.');
  if (journalHas_(requestId)) return { ok: true, already: true, status: str_(rec.row['статус']) };
  var status = str_(rec.row['статус']);
  if (str_(body.expectedStatus) && status !== str_(body.expectedStatus)) {
    return fail_('order_changed', 'Статус идеи уже изменился — обнови панель.');
  }
  var now = new Date();
  var patch = {};
  if (type === 'accept') {
    if (!/^идея/.test(status) && status !== 'новый') return fail_('order_changed', 'Идея уже обработана.');
    patch['статус'] = 'принят';
  } else if (type === 'complete') {
    patch['статус'] = 'выполнен';
    patch['дата_выполнения'] = now;
  } else {
    if (status === 'выполнен' || status === 'отклонён') return fail_('order_changed', 'Идея уже закрыта.');
    patch['статус'] = 'отклонён';
  }
  updateRow_(table, rec.index, patch);
  journalLog_(a.user, 'идея', orderId, str_(rec.row['детали']), patch['статус'], requestId);
  return { ok: true, status: patch['статус'], orderId: orderId };
}

function adminHistory_(body) {
  var a = adminSession_(body);
  if (a.fail) return a.fail;
  var t = journalTable_();
  var rows = t.rows.map(function (x) { return x.row; });
  var events = rows.slice(Math.max(0, rows.length - 100)).reverse().map(function (r) {
    return {
      date: r['дата'],
      actor: str_(r['twitch_id']),
      kind: str_(r['вид']),
      target: str_(r['объект']),
      description: str_(r['описание']),
      status: str_(r['статус']),
      requestId: str_(r['request_id'])
    };
  });
  return { ok: true, events: events, warnings: [], hasMore: rows.length > 100 };
}

function allowedRedirects_() {
  var raw = prop_('ALLOWED_REDIRECT_URIS');
  var list = (raw ? raw.split(',') : LAVKA.DEFAULT_REDIRECT_URIS).map(function (s) { return String(s).trim(); }).filter(Boolean);
  return list;
}

function pkceChallenge_(verifier) {
  if (!/^[A-Za-z0-9._~-]{43,128}$/.test(verifier)) return '';
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, verifier, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
}

function twitchBegin_(body) {
  if (!hasTwitch_()) return fail_('no_twitch', 'Вход через Twitch ещё не настроен — напиши хозяйке.');
  var redirectUri = str_(body.redirectUri || body.redirect_uri);
  if (allowedRedirects_().indexOf(redirectUri) === -1) {
    return fail_('bad_redirect', 'Этот адрес сайта не разрешён для Twitch-входа. Напиши хозяйке.');
  }
  var challenge = str_(body.codeChallenge || body.challenge);
  var ctx = { redirectUri: redirectUri };
  if (challenge) {
    ctx.challenge = challenge;
  } else {
    // PKCE считаем на сервере: тогда вход не сломается, если браузер потерял «память»
    // первого окна (на телефоне Twitch часто открывает вход в новом окне).
    var verifier = randomHex_(32);
    ctx.challenge = pkceChallenge_(verifier);
    ctx.verifier = verifier;
  }
  var state = randomHex_(16);
  CacheService.getScriptCache().put('tw_state_' + state, JSON.stringify(ctx), LAVKA.STATE_TTL_SEC);
  var url = 'https://id.twitch.tv/oauth2/authorize' +
    '?client_id=' + encodeURIComponent(prop_('TWITCH_CLIENT_ID')) +
    '&redirect_uri=' + encodeURIComponent(redirectUri) +
    '&response_type=code&scope=&state=' + encodeURIComponent(state) +
    '&code_challenge=' + encodeURIComponent(ctx.challenge) +
    '&code_challenge_method=S256';
  return { ok: true, url: url, state: state };
}

function twitchCallback_(body) {
  if (!hasTwitch_()) return fail_('no_twitch', 'Twitch-вход ещё не настроен.');
  var state = str_(body.state);
  var cached = state ? CacheService.getScriptCache().get('tw_state_' + state) : null;
  if (!cached) return fail_('bad_state', 'Ссылка входа устарела — попробуй войти ещё раз.');
  var ctx = JSON.parse(cached);
  var verifier = str_(ctx.verifier || body.codeVerifier || body.verifier);
  if (!/^[A-Za-z0-9._~-]{43,128}$/.test(verifier)) return fail_('bad_verifier', 'Не получилось проверить вход — попробуй ещё раз.');
  if (pkceChallenge_(verifier) !== ctx.challenge) return fail_('bad_verifier', 'Проверка входа не сошлась — попробуй ещё раз.');

  var res = UrlFetchApp.fetch('https://id.twitch.tv/oauth2/token', {
    method: 'post',
    muteHttpExceptions: true,
    payload: {
      client_id: prop_('TWITCH_CLIENT_ID'),
      client_secret: prop_('TWITCH_CLIENT_SECRET'),
      code: str_(body.code),
      grant_type: 'authorization_code',
      redirect_uri: ctx.redirectUri,
      code_verifier: verifier
    }
  });
  if (res.getResponseCode() !== 200) {
    console.error('Twitch token: ' + res.getContentText());
    return fail_('twitch_failed', 'Twitch не пустил — нажми «Войти через Twitch» ещё раз.');
  }
  var tokenData = JSON.parse(res.getContentText());
  var me = UrlFetchApp.fetch('https://api.twitch.tv/helix/users', {
    method: 'get',
    muteHttpExceptions: true,
    headers: {
      'Client-Id': prop_('TWITCH_CLIENT_ID'),
      'Authorization': 'Bearer ' + tokenData.access_token
    }
  });
  if (me.getResponseCode() !== 200) return fail_('twitch_failed', 'Twitch не отдал профиль — попробуй ещё раз.');
  var user = JSON.parse(me.getContentText()).data[0];
  if (!user) return fail_('twitch_failed', 'Пустой профиль Twitch.');

  var key = 'tw:' + user.id;
  var publicUser = ensureUser_(key, user.display_name || user.login, String(user.id));
  // если раньше был пароль Лавки для этого ника — привяжем к тому же аккаунту
  var access = accessTable_();
  var rec = findRow_(access, function (r) { return normLogin_(r['login']) === normLogin_(user.login); });
  if (rec) updateRow_(access, rec.index, { 'user_key': key, 'twitch_id': String(user.id) });

  CacheService.getScriptCache().remove('tw_state_' + state);
  var token = createSession_(key, 'twitch');
  var orders = ordersOfKey_(key, 20);
  var shaped = shopUser_(findUserByKey_(key).rec ? findUserByKey_(key).rec.row : {});
  shaped.orders = orders;
  return { ok: true, token: token, user: shaped, orders: orders };
}

function twitchUserByLogin_(login) {
  if (!hasTwitch_()) return null;
  try {
    var appToken = UrlFetchApp.fetch('https://id.twitch.tv/oauth2/token', {
      method: 'post',
      muteHttpExceptions: true,
      payload: {
        client_id: prop_('TWITCH_CLIENT_ID'),
        client_secret: prop_('TWITCH_CLIENT_SECRET'),
        grant_type: 'client_credentials'
      }
    });
    if (appToken.getResponseCode() !== 200) return null;
    var access = JSON.parse(appToken.getContentText()).access_token;
    var res = UrlFetchApp.fetch('https://api.twitch.tv/helix/users?login=' + encodeURIComponent(login), {
      method: 'get',
      muteHttpExceptions: true,
      headers: { 'Client-Id': prop_('TWITCH_CLIENT_ID'), 'Authorization': 'Bearer ' + access }
    });
    if (res.getResponseCode() !== 200) return null;
    var data = JSON.parse(res.getContentText()).data;
    return data && data.length ? data[0] : null;
  } catch (err) {
    console.error('twitchUserByLogin:', err);
    return null;
  }
}
