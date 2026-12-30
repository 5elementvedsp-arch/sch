const USERS_SHEET = 'users';
const SESSIONS_SHEET = 'sessions';
const SECTIONS_SHEET = 'sections';
const VISITS_SHEET = 'page_visits';
const OPEN_VISITS_SHEET = 'visits_open';   // 4.2
const LOGIN_SUCCESS_SHEET = 'login_success';
const CONTENT_SHEET = 'content_settings';
const TTL_MIN = 20;
const TTL_BY_ROLE = { admin: 60, user: 20 };
const MAX_ATTEMPTS = 5;
const MAX_GLOBAL_ATTEMPTS = 30;
const MAX_SESSIONS = 1;
const ATTEMPT_WINDOW_SEC = 600;
const DIGEST_EMAIL = 'alexandr.kurashevich@patio-minsk.by';
const NEW_YEAR_2027_START_ISO = '2026-12-31T16:00:00+03:00';
const NEW_YEAR_2027_END_ISO = '2027-01-12T18:00:00+03:00';

const ASSISTANT_MODEL = 'gemini-3.5-flash';
const ASSISTANT_MODEL_FALLBACKS = ['gemini-3.8-flash', 'gemini-3.5-flash-lite'];
const ASSISTANT_HOURLY_LIMIT = 150;
const ASSISTANT_GLOBAL_RPM_LIMIT = 10;
const ASSISTANT_MAX_ATTEMPTS_PER_MODEL = 1;
const ASSISTANT_MODEL_COOLDOWN_SEC = 120;
const KB_MAX_CHUNKS = 8;

const ASSISTANT_CACHE_TTL = 3 * 3600;
const ASSISTANT_SIM_THRESHOLD = 0.75;
const FAQ_PREFIX = 'aians11:';
const FAQ_IDX_KEY = 'aiqidx11';

function portalRedesignProperty_(name) {
  try {
    return PropertiesService.getScriptProperties().getProperty(name) || '';
  } catch (e) {
    return '';
  }
}

function portalRedesignFileIds_() {
  var raw = portalRedesignProperty_('NRP_FILE_IDS');
  if (!raw) return new Set();
  return new Set(raw.split(',').map(function (id) { return id.trim(); }).filter(function (id) { return id.length >= 10; }));
}

const ASSISTANT_HTML_FILES = ['Loyal', 'Neobsl', 'Instr', 'NineEleven', 'Act', 'To', 'Dashboard', 'Nrp2', 'Admin'];
const ASSISTANT_SHEET_BLACKLIST = ['users','sessions','sections','page_visits','admin_log','logins','login_attempts','login_success','content_settings','ai_log','ai_kb','ai_sources'];

// ===================== AUTH HELPERS =====================

function getTtlMin_(role) {
  return TTL_BY_ROLE[String(role || 'user').toLowerCase()] || TTL_MIN;
}

function hashToken_(token) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token, Utilities.Charset.UTF_8);
  return raw.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

function requireAdmin_(token) {
  const s = validateToken_(token);
  if (!s || String(s.role).toLowerCase() !== 'admin') return null;
  return s;
}

function logAdmin_(adminLogin, action, target) {
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName('admin_log');
    if (!sh) { sh = ss.insertSheet('admin_log'); sh.appendRow(['timestamp', 'admin', 'action', 'target']); }
    sh.appendRow([new Date(), adminLogin, action, target]);
  } catch (err) {}
}

function findColLike_(headers, names, fallback) {
  for (let i = 0; i < names.length; i++) {
    const want = names[i].toLowerCase();
    for (let j = 0; j < headers.length; j++) {
      if (headers[j].indexOf(want) >= 0) return j;
    }
  }
  return fallback;
}

function getShopForLogin_(login) {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
    if (!sh) return '';
    const data = sh.getDataRange().getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());
    const colLogin = findColLike_(headers, ['login', 'логин'], 0);
    const colShop = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], -1);
    if (colShop < 0) return '';
    const want = String(login || '').trim().toLowerCase();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][colLogin] || '').trim().toLowerCase() === want) return String(data[i][colShop] || '').trim();
    }
  } catch (err) {}
  return '';
}

// ===================== 4.2 VISITS (закрытые + открытые) =====================

function ensureVisitsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(VISITS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(VISITS_SHEET);
    sh.getRange(1, 1, 1, 6).setValues([['open_ts', 'login', 'shop', 'page', 'duration_sec', 'open_date']]);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold');
    sh.getRange(1, 6, sh.getMaxRows(), 1).setNumberFormat('@');
  } else if (sh.getLastColumn() < 6) {
    const lastRow = sh.getLastRow();
    const tz = ss.getSpreadsheetTimeZone();
    const now = new Date();
    sh.getRange(1, 6).setValue('open_date').setFontWeight('bold');
    if (lastRow >= 2) {
      const data = sh.getRange(2, 1, lastRow - 1, 5).getValues();
      const dates = [];
      for (let i = 0; i < data.length; i++) {
        const d = data[i][0];
        dates.push([d ? Utilities.formatDate(new Date(d), tz, 'yyyy_MM_dd') : '']);
        if (data[i][4] === '' || data[i][4] === null) {
          const openTs = d ? new Date(d) : null;
          if (openTs) {
            const dur = Math.min(Math.round((now - openTs) / 1000), TTL_MIN * 60);
            sh.getRange(i + 2, 5).setValue(dur);
          }
        }
      }
      sh.getRange(2, 6, dates.length, 1).setNumberFormat('@').setValues(dates);
    }
  }
  return sh;
}

function ensureOpenVisitsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(OPEN_VISITS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(OPEN_VISITS_SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['open_ts', 'login', 'shop', 'page']]);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold');
  }
  return sh;
}

function logPageOpen_(login, shop, page) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ensureVisitsSheet_();
    const open = ensureOpenVisitsSheet_();
    const tz = ss.getSpreadsheetTimeZone();
    const now = new Date();

    const od = open.getDataRange().getValues();
    for (let i = od.length - 1; i >= 1; i--) {
      if (String(od[i][1] || '').toLowerCase() !== String(login).toLowerCase()) continue;
      const openTs = new Date(od[i][0]);
      const dur = Math.min(Math.round((now - openTs) / 1000), TTL_MIN * 60);
      const dateStr = Utilities.formatDate(openTs, tz, 'yyyy_MM_dd');
      sh.appendRow([openTs, od[i][1], od[i][2], od[i][3], dur, dateStr]);
      const newRow = sh.getLastRow();
      try { sh.getRange(newRow, 6).setNumberFormat('@'); } catch (e) {}
      open.deleteRow(i + 1);
    }

    open.appendRow([now, String(login || ''), String(shop || ''), String(page || '')]);
  } catch (err) {}
}

function endPageVisit(token, page) {
  const s = validateToken_(token);
  if (!s) return { ok: false };
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ensureVisitsSheet_();
    const open = ensureOpenVisitsSheet_();
    const tz = ss.getSpreadsheetTimeZone();
    const now = new Date();

    const od = open.getDataRange().getValues();
    for (let i = od.length - 1; i >= 1; i--) {
      if (String(od[i][1] || '').toLowerCase() !== s.login.toLowerCase()) continue;
      if (String(od[i][3] || '') !== String(page || '')) continue;
      const openTs = new Date(od[i][0]);
      if (now - openTs < 15000) continue;
      const dur = Math.max(0, Math.round((now - openTs) / 1000));
      const dateStr = Utilities.formatDate(openTs, tz, 'yyyy_MM_dd');
      sh.appendRow([od[i][0], od[i][1], od[i][2], od[i][3], dur, dateStr]);
      const newRow = sh.getLastRow();
      try { sh.getRange(newRow, 6).setNumberFormat('@'); } catch (e) {}
      open.deleteRow(i + 1);
      return { ok: true };
    }
  } catch (err) {}
  return { ok: false };
}

function getPageActivity(token, loginFilter) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(VISITS_SHEET);
  const openSh = ensureOpenVisitsSheet_();
  const want = String(loginFilter || '').trim().toLowerCase();
  const rows = [];

  if (sh && sh.getLastRow() >= 2) {
    const data = sh.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1 && rows.length < 200; i--) {
      if (want && String(data[i][1] || '').toLowerCase() !== want) continue;
      const d = data[i][4];
      rows.push({
        ts: data[i][0] ? new Date(data[i][0]).toLocaleString('ru-RU') : '',
        login: String(data[i][1] || ''),
        shop: String(data[i][2] || ''),
        page: String(data[i][3] || ''),
        open: false,
        dur: (d === '' || d === null) ? 0 : Number(d),
        _ord: data[i][0] ? new Date(data[i][0]).getTime() : 0
      });
    }
  }

  if (openSh && openSh.getLastRow() >= 2) {
    const od = openSh.getDataRange().getValues();
    for (let i = od.length - 1; i >= 1; i--) {
      if (want && String(od[i][1] || '').toLowerCase() !== want) continue;
      rows.push({
        ts: od[i][0] ? new Date(od[i][0]).toLocaleString('ru-RU') : '',
        login: String(od[i][1] || ''),
        shop: String(od[i][2] || ''),
        page: String(od[i][3] || ''),
        open: true,
        dur: 0,
        _ord: od[i][0] ? new Date(od[i][0]).getTime() : 0
      });
    }
  }

  rows.sort(function (a, b) { return b._ord - a._ord; });
  rows.forEach(function (r) { delete r._ord; });
  return { ok: true, rows: rows.slice(0, 200) };
}

function getPageActivitySummary(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const todayStr = Utilities.formatDate(now, tz, 'yyyy_MM_dd');

  const map = {};

  const sh = ensureVisitsSheet_();
  if (sh && sh.getLastRow() >= 2) {
    const lastRow = sh.getLastRow();
    const dateCol = 6;
    let matches = [];
    try {
      matches = sh.getRange(2, dateCol, lastRow - 1, 1).createTextFinder(todayStr).findAll();
    } catch (e) { matches = []; }

    if (matches.length) {
      const rowNums = matches.map(function (r) { return r.getRow(); });
      const minRow = Math.min.apply(null, rowNums);
      const maxRow = Math.max.apply(null, rowNums);
      const block = sh.getRange(minRow, 1, maxRow - minRow + 1, 5).getValues();
      for (let k = 0; k < rowNums.length; k++) {
        const data = block[rowNums[k] - minRow];
        if (!data || !data[0]) continue;
        const openTs = new Date(data[0]);
        const login = String(data[1] || '').trim();
        if (!login) continue;
        const key = login.toLowerCase();
        if (!map[key]) map[key] = { login: login, shop: String(data[2] || ''), total: 0, visits: 0, lastTime: '', lastPage: '', open: false, _ord: 0 };
        const u = map[key];
        if (!u.shop && data[2]) u.shop = String(data[2]);
        const d = data[4];
        u.visits++;
        if (d === '' || d === null) {
          u.open = true;
          u.total += Math.min(Math.round((now - openTs) / 1000), TTL_MIN * 60);
        } else {
          u.total += Number(d) || 0;
        }
        if (openTs.getTime() > u._ord) {
          u._ord = openTs.getTime();
          u.lastTime = Utilities.formatDate(openTs, tz, 'HH:mm');
          u.lastPage = String(data[3] || '');
        }
      }
    }
  }

  const openSh = ensureOpenVisitsSheet_();
  const od = openSh.getDataRange().getValues();
  for (let i = 1; i < od.length; i++) {
    if (!od[i][0]) continue;
    const openTs = new Date(od[i][0]);
    if (openTs < todayStart) continue;
    const login = String(od[i][1] || '').trim();
    if (!login) continue;
    const key = login.toLowerCase();
    if (!map[key]) map[key] = { login: login, shop: String(od[i][2] || ''), total: 0, visits: 0, lastTime: '', lastPage: '', open: false, _ord: 0 };
    const u = map[key];
    if (!u.shop && od[i][2]) u.shop = String(od[i][2]);
    u.visits++;
    u.open = true;
    u.total += Math.min(Math.round((now - openTs) / 1000), TTL_MIN * 60);
    if (openTs.getTime() > u._ord) {
      u._ord = openTs.getTime();
      u.lastTime = Utilities.formatDate(openTs, tz, 'HH:mm');
      u.lastPage = String(od[i][3] || '');
    }
  }

  const users = Object.values(map).sort(function (a, b) { return b._ord - a._ord; });
  users.forEach(function (u) { delete u._ord; });
  return { ok: true, users: users };
}

// ===================== NRP FILE PROXY =====================


function nrpGetPdf(token, fileId) {
  const s = validateToken_(token);
  if (!s) return { ok: false, error: 'Требуется авторизация' };
  const id = String(fileId || '').trim();
  if (!/^[a-zA-Z0-9_-]{10,}$/.test(id) || !portalRedesignFileIds_().has(id)) {
    return { ok: false, error: 'Файл не разрешён к показу' };
  }
  try {
    const file = DriveApp.getFileById(id);
    let blob;
    try { blob = file.getAs('application/pdf'); } catch (e2) { blob = file.getBlob(); }
    const bytes = blob.getBytes();
    if (bytes.length > 10 * 1024 * 1024) {
      return { ok: false, error: 'Файл слишком большой (>10 МБ) для предпросмотра' };
    }
    const b64 = Utilities.base64Encode(bytes);
    const title = String(file.getName()).replace(/[<>&"']/g, '').replace(/\\/g, '');
    const ct = String(blob.getContentType() || '');
    let isPdf = false;
    for (let i = 0; i < Math.min(bytes.length, 1024) - 3; i++) {
      if (bytes[i] === 0x25 && bytes[i+1] === 0x50 && bytes[i+2] === 0x44 && bytes[i+3] === 0x46) { isPdf = true; break; }
    }
    Logger.log('NRP pdf by=%s size=%s ct=%s isPdf=%s', s.login, bytes.length, ct, isPdf);
    if (isPdf) return { ok: true, kind: 'pdf', b64: b64, title: title, size: bytes.length };
    if (ct.indexOf('image/') === 0) return { ok: true, kind: 'image', b64: b64, title: title, size: bytes.length, mime: ct };
    return { ok: false, error: 'Файл не PDF и не изображение (тип: ' + (ct || 'неизвестно') + ')' };
  } catch (err) {
    return { ok: false, error: 'Файл недоступен: ' + (err && err.message ? err.message : err) };
  }
}

function nrpGetPdfJs() {
  const cache = CacheService.getScriptCache();
  const meta = cache.get('nrp:pdfjs:meta');
  if (meta) {
    const n = Number(meta) || 0;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push('nrp:pdfjs:' + i);
    const parts = cache.getAll(keys);
    let src = '', ok = true;
    for (let i = 0; i < n; i++) {
      if (!parts['nrp:pdfjs:' + i]) { ok = false; break; }
      src += parts['nrp:pdfjs:' + i];
    }
    if (ok) return { ok: true, lib: src, worker: cache.get('nrp:pdfjsw:0') || '' };
  }
  const get = function (url) {
    const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('HTTP ' + r.getResponseCode() + ' для ' + url);
    return r.getContentText();
  };
  let lib, worker;
  try {
    lib = get('https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js');
    worker = get('https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js');
  } catch (err) {
    return { ok: false, error: 'Не удалось получить pdf.js: ' + (err && err.message ? err.message : err) };
  }
  try {
    const kv = {};
    for (let i = 0; i * 90000 < lib.length; i++) kv['nrp:pdfjs:' + i] = lib.substring(i * 90000, (i + 1) * 90000);
    cache.putAll(kv, 21600);
    cache.put('nrp:pdfjs:meta', String(Math.ceil(lib.length / 90000)), 21600);
    const kvw = {};
    for (let i = 0; i * 90000 < worker.length; i++) kvw['nrp:pdfjsw:' + i] = worker.substring(i * 90000, (i + 1) * 90000);
    cache.putAll(kvw, 21600);
  } catch (e) {}
  return { ok: true, lib: lib, worker: worker };
}
// ===================== doGet / doPost / прочее =====================

function doGet(e) {
  const p = (e && e.parameter) || {};
  const token = String(p.token || '').trim();

  // === Прокси файла Drive для iframe портала ===
  if (p.file) {
    const s = validateToken_(token);
    if (!s) return _refusePage_('Требуется авторизация');
    const id = String(p.file).trim();
    if (!/^[a-zA-Z0-9_-]{10,}$/.test(id) || !portalRedesignFileIds_().has(id)) {
      return _refusePage_('Файл не разрешён к показу');
    }
    try {
      const file = DriveApp.getFileById(id);
      let blob;
      try { blob = file.getAs('application/pdf'); } catch (e2) { blob = file.getBlob(); }
      const bytes = blob.getBytes();
      if (bytes.length > 15 * 1024 * 1024) return _refusePage_('Файл слишком большой (>15 МБ)');
      const b64 = Utilities.base64Encode(bytes);
      const title = String(file.getName()).replace(/[<>&"']/g, '').replace(/\\/g, '');

      const html =
        '<!doctype html><html><head><meta charset="utf-8"><title>' + title + '</title>' +
        '<style>html,body{margin:0;padding:0;background:#3f4247;font-family:Arial,sans-serif;height:100%}' +
        '#bar{position:sticky;top:0;z-index:5;background:#1e293b;padding:8px 12px;display:flex;gap:10px;align-items:center}' +
        '#bar span{color:#cbd5e1;font-size:13px;flex:1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}' +
        '#dl{background:#3b82f6;color:#fff;border:0;border-radius:6px;padding:6px 14px;font-size:13px;cursor:pointer}' +
        '#dl:hover{background:#2563eb}' +
        'iframe{border:0;width:100%;height:calc(100vh - 45px);display:block}' +
        '</style></head><body>' +
        '<div id="bar"><span>' + title + '</span><button id="dl">Скачать PDF</button></div>' +
        '<iframe id="view" title="Просмотр PDF"></iframe>' +
        '<script>' +
        'var B64="' + b64 + '";' +
        'function toBytes(){var bin=atob(B64),a=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)a[i]=bin.charCodeAt(i);return a;}' +
        'var bytes=toBytes();' +
        'var blobUrl=URL.createObjectURL(new Blob([bytes],{type:"application/pdf"}));' +
        'document.getElementById("dl").onclick=function(){' +
        '  var a=document.createElement("a");a.href=blobUrl;a.download="' + title + '.pdf";document.body.appendChild(a);a.click();' +
        '};' +
        'document.getElementById("view").src=blobUrl;' +
        '</script></body></html>';

      Logger.log('NRP proxy file=%s by=%s size=%s', id, s.login, bytes.length);
      return HtmlService.createHtmlOutput(html)
        .setTitle(title)
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (err) {
      Logger.log('doGet file error: ' + (err && err.stack ? err.stack : err));
      return _refusePage_('Файл недоступен. Повторите попытку или сообщите администратору.');
    }
  }

  const page = String(p.page || '').trim().toLowerCase();

  if (page) {
    ensureSectionsSheet_();
    let meta = pageMeta_(page);
    if (page === '2027') {
      meta = {
        roles: '',
        active: true,
        file: '2027',
        title: meta && meta.title ? meta.title : 'Новогодний режим 2027'
      };
    }
    if (!meta || !meta.file) return _refusePage_('Раздел не найден');

    const s = validateToken_(token);
    if (!s) {
      return HtmlService.createHtmlOutput(
        '<!doctype html><meta charset="utf-8"><body style="font-family:Arial;padding:40px;text-align:center;color:#b42318">' +
        '<h2>Доступ запрещён</h2><p>Требуется авторизация. Откройте портал и войдите заново.</p></body>'
      ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (maintenanceEnabled_() && String(s.role).toLowerCase() !== 'admin') return _refusePage_(maintenanceMessage_());
    if (page === 'assistant' && String(s.role).toLowerCase() !== 'admin') {
      return _refusePage_('Раздел доступен только администраторам');
    }
    if (!meta.active) return _refusePage_('Раздел отключён');
    const newYearControl = page === 'dashboard' && String(s.role).toLowerCase() !== 'admin' && newYear2027Active_();
    if (newYearControl) {
      meta = {
        roles: '',
        active: true,
        file: '2027',
        title: 'Контроль — временно недоступен'
      };
    }
    if (!roleAllowed_(meta.roles, s.role)) return _refusePage_('Нет доступа к этому разделу');
    if (page === '2027' && !newYear2027Active_()) {
      return _refusePage_(newYear2027UnavailableMessage_());
    }

    try { logPageOpen_(s.login, s.shop, page); } catch (err) {}

    try {
      const tpl = HtmlService.createTemplateFromFile(meta.file);
      tpl.pageToken = token;
      tpl.pageShop = s.shop || '';
      tpl.pageRole = s.role || 'user';
      tpl.pageKey = page;
      tpl.deployUrl = ScriptApp.getService().getUrl() || '';
      tpl.dashboardApiUrl = portalRedesignProperty_('DASHBOARD_API_URL');
      return tpl.evaluate()
        .setTitle(meta.title ? (meta.title + ' — Сервис') : 'Сервис')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (err) {
      Logger.log('doGet page error [' + page + ']: ' + (err && err.stack ? err.stack : err));
      return HtmlService.createHtmlOutput(
        '<!doctype html><meta charset="utf-8"><body style="font-family:Arial;padding:40px;text-align:center;color:#667085">' +
        '<h2>Ошибка загрузки раздела</h2>' +
        '<p>Не удалось загрузить раздел. Повторите попытку или сообщите администратору.</p></body>'
      ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Сервис')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const token = String((e && e.parameter && e.parameter.token) || '');
    if (token) {
      const s = validateToken_(token);
      if (s) closeOpenVisit_(s.login);
      deleteSessionByToken_(token);
    }
  } catch (err) {}
  return ContentService.createTextOutput('ok');
}

function closeOpenVisit_(login) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ensureVisitsSheet_();
    const open = ensureOpenVisitsSheet_();
    const tz = ss.getSpreadsheetTimeZone();
    const now = new Date();

    const od = open.getDataRange().getValues();
    for (let i = od.length - 1; i >= 1; i--) {
      if (String(od[i][1] || '').toLowerCase() !== String(login).toLowerCase()) continue;
      const openTs = new Date(od[i][0]);
      const dur = Math.min(Math.max(0, Math.round((now - openTs) / 1000)), TTL_MIN * 60);
      const dateStr = Utilities.formatDate(openTs, tz, 'yyyy_MM_dd');
      sh.appendRow([od[i][0], od[i][1], od[i][2], od[i][3], dur, dateStr]);
      const newRow = sh.getLastRow();
      try { sh.getRange(newRow, 6).setNumberFormat('@'); } catch (e) {}
      open.deleteRow(i + 1);
    }
  } catch (err) {}
}

function deleteSessionByToken_(token) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return;
  const data = sh.getDataRange().getValues();
  const hash = hashToken_(token);
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === hash) {
      sh.deleteRow(i + 1);
      try { CacheService.getScriptCache().remove('sess:' + hash); } catch (e) {}
      break;
    }
  }
}

function _refusePage_(message) {
  return HtmlService.createHtmlOutput(
    '<!doctype html><meta charset="utf-8"><body style="font-family:Arial;padding:40px;text-align:center;color:#b42318">' +
    '<h2>' + String(message || 'Доступ запрещён') + '</h2></body>'
  ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function pageMeta_(page) {
  const cache = CacheService.getScriptCache();
  const gen = cache.get('sectionsGen') || '0';
  const ck = 'pageMeta:' + gen + ':' + page;
  const c = cache.get(ck);
  if (c) { try { return JSON.parse(c); } catch (e) {} }

  const sh = SpreadsheetApp.getActive().getSheetByName(SECTIONS_SHEET);
  if (!sh) return null;
  const data = sh.getDataRange().getValues();
  const want = '__page=' + page;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[2] || '').trim() !== want) continue;
    const rawActive = row[5];
    const active = rawActive === true || String(rawActive).trim().toLowerCase() === 'true' || rawActive === 1;
    const meta = {
      roles: String(row[6] || '').trim(),
      active: active,
      file: String(row[7] || '').trim(),
      title: String(row[1] || page)
    };
    try { cache.put(ck, JSON.stringify(meta), 60); } catch (e) {}
    return meta;
  }
  return null;
}

function getDeploymentUrl() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (err) { return ''; }
}

function newYear2027Active_(now) {
  const current = now instanceof Date ? now : new Date();
  const settings = getContentSettings_();
  if (!contentBool_(settings.newyear_enabled)) return false;
  const start = new Date(settings.newyear_start || NEW_YEAR_2027_START_ISO).getTime();
  const end = new Date(settings.newyear_end || NEW_YEAR_2027_END_ISO).getTime();
  if (!isFinite(start) || !isFinite(end)) return false;
  return current.getTime() >= start && current.getTime() <= end;
}

function newYear2027UnavailableMessage_() {
  const settings = getContentSettings_();
  if (!contentBool_(settings.newyear_enabled)) return 'Новогодний режим 2027 сейчас отключён администратором.';
  const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'UTC';
  const start = new Date(settings.newyear_start || NEW_YEAR_2027_START_ISO);
  const end = new Date(settings.newyear_end || NEW_YEAR_2027_END_ISO);
  if (isNaN(start.getTime()) || isNaN(end.getTime())) return 'Новогодний режим 2027 сейчас недоступен.';
  return 'Новогодний режим доступен с ' + Utilities.formatDate(start, timeZone, 'dd.MM.yyyy HH:mm') +
    ' по ' + Utilities.formatDate(end, timeZone, 'dd.MM.yyyy HH:mm') + ' (часовой пояс таблицы).';
}

function newYear2027ExtractText_(raw, pattern) {
  const match = String(raw || '').match(pattern);
  if (!match) return '';
  return String(match[1] || '')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&quot;/gi, '"')
    .replace(/&#0?39;/g, "'")
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&amp;/gi, '&')
    .replace(/\s+/g, ' ')
    .trim();
}

function getNewYear2027Info() {
  const active = newYear2027Active_();
  let text = 'С Новым 2027 годом! Дата возвращения: 13.01.2027.';
  try {
    const raw = HtmlService.createTemplateFromFile('2027').getRawContent();
    const greeting = newYear2027ExtractText_(raw, /<h1[^>]*class=["'][^"']*title[^"']*["'][^>]*>([\s\S]*?)<\/h1>/i);
    const status = newYear2027ExtractText_(raw, /<h2[^>]*id=["']statusTitle["'][^>]*>([\s\S]*?)<\/h2>/i);
    const notice = newYear2027ExtractText_(raw, /<p[^>]*class=["'][^"']*notice[^"']*["'][^>]*>([\s\S]*?)<\/p>/i);
    const returnDate = newYear2027ExtractText_(raw, /<span[^>]*class=["'][^"']*date-value[^"']*["'][^>]*>([\s\S]*?)<\/span>/i);
    const parts = [greeting, status, notice, returnDate ? 'Дата возвращения: ' + returnDate : ''].filter(Boolean);
    if (parts.length) text = parts.join(' • ');
  } catch (e) {}
  return { ok: true, active: active, text: text.slice(0, 700) };
}

// ===================== checkLogin =====================

function checkLogin(login, password, deviceInfoJson) {
  login = String(login || '').trim();
  password = String(password || '');
  if (!login || !password) return { ok: false, error: 'Заполните логин и пароль' };

  let deviceInfo = {};
  try { deviceInfo = JSON.parse(deviceInfoJson || '{}'); } catch (err) {}

  const cache = CacheService.getScriptCache();
  const rlKey = 'rl:' + login.toLowerCase();
  const globalKey = 'rl:_global';
  const uniqKey = 'rl:_uniq';

  const attempts = Number(cache.get(rlKey) || 0);
  if (attempts >= MAX_ATTEMPTS) {
    try { recordFailedLogin_(login, 'Превышен лимит попыток', deviceInfo); } catch (err) {}
    return { ok: false, error: 'Слишком много попыток для этого логина. Повторите позже.' };
  }

  const unifiedError = 'Неверный логин или пароль';
  const fail = (reason) => {
    try { recordFailedLogin_(login, reason, deviceInfo); } catch (err) {}
    try {
      cache.put(rlKey, String(attempts + 1), ATTEMPT_WINDOW_SEC);
      const g = Number(cache.get(globalKey) || 0) + 1;
      cache.put(globalKey, String(g), ATTEMPT_WINDOW_SEC);
      const uniq = new Set(String(cache.get(uniqKey) || '').split('|').filter(Boolean));
      uniq.add(login.toLowerCase());
      cache.put(uniqKey, Array.from(uniq).join('|'), ATTEMPT_WINDOW_SEC);
      if (g > MAX_GLOBAL_ATTEMPTS) {
        return { ok: false, error: 'Слишком много попыток входа. Повторите через несколько минут.' };
      }
      const delay = Math.min(1500, g * 50);
      if (delay > 0) Utilities.sleep(delay);
    } catch (err) {}
    return { ok: false, error: unifiedError };
  };

  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) return { ok: false, error: 'Лист users не найден' };
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return { ok: false, error: 'Нет пользователей' };

  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const colLogin  = findColLike_(headers, ['login', 'логин'], 0);
  const colHash   = findColLike_(headers, ['hash', 'хеш', 'пароль', 'password'], 1);
  const colSalt   = findColLike_(headers, ['salt', 'соль'], 2);
  const colActive = findColLike_(headers, ['active', 'активен'], 3);
  const colRole   = findColLike_(headers, ['role', 'роль'], 4);
  const colShop   = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], -1);

  let found = null;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowLogin = String(row[colLogin] || '').trim();
    if (rowLogin && rowLogin.toLowerCase() === login.toLowerCase()) { found = row; break; }
  }
  if (!found) return fail('Пользователь не найден');

  const rawActive = found[colActive];
  const active = rawActive === true || String(rawActive).trim().toLowerCase() === 'true' || rawActive === 1;
  if (!active) return fail('Аккаунт отключён');

  const storedHash = String(found[colHash] || '').trim();
  const salt = String(found[colSalt] || '').trim();
  const isRealHash = salt && salt !== '...' && storedHash.length === 64 && /^[0-9a-f]+$/i.test(storedHash);
  const passwordOk = isRealHash ? hashPassword_(password, salt) === storedHash.toLowerCase() : password === storedHash;
  if (!passwordOk) return fail('Неверный пароль');

  const requestedRole = String(found[colRole] || 'user').trim() || 'user';
  if (maintenanceEnabled_() && requestedRole.toLowerCase() !== 'admin') {
    return { ok: false, error: maintenanceMessage_(), maintenance: true };
  }
  cache.remove(rlKey);

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) return { ok: false, error: 'Сервер занят, попробуйте войти ещё раз через минуту' };

    const activeCount = countActiveSessions_(login);
    if (activeCount >= MAX_SESSIONS) {
      const waitMin = getWaitMinutesForLogin_(login);
      let msg = 'Под этим логином уже есть активный сеанс. Завершите его кнопкой «Выйти»';
      if (waitMin > 0) msg += ' или повторите попытку через ~' + waitMin + ' мин.';
      else msg += ' или повторите попытку позже.';
      return { ok: false, error: msg };
    }

    const token = Utilities.getUuid();
    const role = String(found[colRole] || 'user').trim() || 'user';
    const rowLogin = String(found[colLogin] || '').trim();
    const rowShop = colShop >= 0 ? String(found[colShop] || '').trim() : '';
    saveSession_(token, rowLogin, role, deviceInfo, rowShop);
    try { recordLogin_(rowLogin, deviceInfo, rowShop); } catch (err) {}
    return { ok: true, token, login: rowLogin, role, shop: rowShop };
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (err) {} }
  }
}
// ===================== SECTIONS =====================

function ensureSectionsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SECTIONS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SECTIONS_SHEET);
    sh.appendRow(['key', 'title', 'url', 'mode', 'order', 'active', 'roles', 'file']);
    sh.appendRow(['kontrol', 'Контроль', '__page=dashboard', 'iframe', 1, true, '', 'Dashboard']);
    sh.appendRow(['act', 'Акт проверки качества', '__page=act', 'iframe', 2, true, '', 'Act']);
    sh.appendRow(['nrp', 'НРП образы актов', '__page=nrp', 'iframe', 3, true, '', 'Nrp2']);
    sh.appendRow(['instr', 'Инструкции', '__page=instr', 'iframe', 4, true, '', 'Instr']);
    sh.appendRow(['neobsl', 'Необслуживаемый товар',
      portalRedesignProperty_('NEOBSL_URL'),
      'iframe', 5, true, '', '']);
    sh.appendRow(['to', 'ТО', '__page=to', 'iframe', 6, true, '', 'To']);
    sh.appendRow(['loyal', 'Лояльность',
      portalRedesignProperty_('LOYALTY_URL'),
      'link', 7, true, '', '']);
    sh.appendRow(['911', '911', '__page=911', 'iframe', 8, true, '', 'NineEleven']);
    sh.appendRow(['admin', 'Администрирование', '__page=admin', 'iframe', 9, true, 'admin', 'Admin']);
    sh.appendRow(['assistant', 'Поиск по документам', '__page=assistant', 'iframe', 10, true, 'admin', 'Assistant']);
    return sh;
  }

  if (sh.getLastColumn() < 8) {
    sh.getRange(1, 8).setValue('file').setFontWeight('bold');
    const keyToFile = {
      kontrol: 'Dashboard', act: 'Act', nrp: 'Nrp2', instr: 'Instr',
      to: 'To', '911': 'NineEleven', admin: 'Admin', neobsl: '', loyal: '', assistant: 'Assistant'
    };
    const d = sh.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) {
      const key = String(d[i][0] || '').trim();
      sh.getRange(i + 1, 8).setValue(keyToFile[key] || '');
    }
  }

  const d2 = sh.getDataRange().getValues();
  let hasAdmin = false;
  let hasAssistant = false;
  for (let i = 1; i < d2.length; i++) {
    const key = String(d2[i][0] || '').trim();
    if (key === 'admin') hasAdmin = true;
    if (key === 'assistant') hasAssistant = true;
  }
  if (!hasAdmin) {
    sh.appendRow(['admin', 'Администрирование', '__page=admin', 'iframe', 9, true, 'admin', 'Admin']);
  }
  if (!hasAssistant) {
    sh.appendRow(['assistant', 'Поиск по документам', '__page=assistant', 'iframe', 10, true, 'admin', 'Assistant']);
  }
  return sh;
}

function roleAllowed_(rolesCell, userRole) {
  const raw = String(rolesCell || '').trim();
  if (!raw) return true;
  const list = raw.split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
  if (!list.length) return true;
  return list.includes(String(userRole || 'user').toLowerCase());
}

function getSections(token) {
  const s = validateToken_(token);
  if (!s) return { ok: false, error: 'Сессия истекла, войдите заново' };
  if (maintenanceEnabled_() && String(s.role).toLowerCase() !== 'admin') {
    return { ok: false, error: maintenanceMessage_(), maintenance: true };
  }

  const cache = CacheService.getScriptCache();
  const gen = cache.get('sectionsGen') || '0';
  const ck = 'sections-v3:' + gen + ':' + s.role;
  const c = cache.get(ck);
  if (c) { try { return { ok: true, sections: JSON.parse(c), role: s.role }; } catch (e) {} }

  const sh = ensureSectionsSheet_();
  const data = sh.getDataRange().getValues();
  const out = [];
  let assistantAdded = false;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const key = String(row[0] || '').trim();
    if (!key) continue;
    const active = row[5] === true || String(row[5]).trim().toLowerCase() === 'true' || row[5] === 1;
    if (!active) continue;
    if (!roleAllowed_(row[6], s.role)) continue;
    const title = String(row[1] || key);
    const url = String(row[2] || '').trim();
    const file = String(row[7] || '').trim();
    if (key === '2027' || key === 'newyear2027' || file === '2027' || url === '__page=2027') continue;
    const isAssistant = file === 'Assistant' || url === '__page=assistant' || /помощник|поиск по документам/i.test(title);
    if (isAssistant) {
      if (assistantAdded || String(s.role).toLowerCase() !== 'admin') continue;
      assistantAdded = true;
      out.push({ key: 'assistant', title: 'Поиск по документам', url: '__page=assistant', mode: 'iframe', order: 10 });
      continue;
    }
    out.push({
      key: key,
      title: title,
      url: url,
      mode: String(row[3] || 'iframe').trim().toLowerCase() || 'iframe',
      order: Number(row[4]) || 0
    });
  }
  out.sort((a, b) => a.order - b.order);
  try { cache.put(ck, JSON.stringify(out), 60); } catch (e) {}
  return { ok: true, sections: out, role: s.role };
}

// ===================== PORTAL CONTENT =====================

function contentDefaults_() {
  return {
    banner_text: '',
    banner_type: 'info',
    banner_active: false,
    maintenance_enabled: false,
    maintenance_message: 'Портал временно недоступен из-за технических работ. Попробуйте позже.',
    newyear_enabled: true,
    newyear_start: NEW_YEAR_2027_START_ISO,
    newyear_end: NEW_YEAR_2027_END_ISO
  };
}

function contentBool_(value) {
  return value === true || value === 1 || String(value || '').trim().toLowerCase() === 'true' ||
    String(value || '').trim() === '1';
}

function ensureContentSettingsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONTENT_SHEET);
  if (!sh) sh = ss.insertSheet(CONTENT_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['key', 'value']);
    sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  } else if (sh.getLastColumn() < 2) {
    sh.getRange(1, 1, 1, 2).setValues([['key', 'value']]);
    sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  }
  return sh;
}

function getContentSettings_() {
  const result = contentDefaults_();
  const sh = SpreadsheetApp.getActive().getSheetByName(CONTENT_SHEET);
  if (!sh || sh.getLastRow() < 2) return result;
  const data = sh.getDataRange().getValues();
  const allowed = Object.keys(result);
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0] || '').trim();
    if (allowed.indexOf(key) < 0) continue;
    result[key] = data[i][1] === null || data[i][1] === undefined ? '' : String(data[i][1]);
  }
  return result;
}

function saveContentSettingsValues_(values) {
  const sh = ensureContentSettingsSheet_();
  const data = sh.getDataRange().getValues();
  const rows = {};
  for (let i = 1; i < data.length; i++) rows[String(data[i][0] || '').trim()] = i + 1;
  Object.keys(values).forEach(key => {
    const value = values[key] === null || values[key] === undefined ? '' : String(values[key]);
    if (rows[key]) sh.getRange(rows[key], 2).setValue(value);
    else sh.appendRow([key, value]);
  });
}

function getSectionsForAdmin_() {
  const sh = ensureSectionsSheet_();
  const data = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const key = String(row[0] || '').trim();
    if (!key) continue;
    out.push({
      key: key,
      title: String(row[1] || key),
      url: String(row[2] || ''),
      mode: String(row[3] || 'iframe').toLowerCase(),
      order: Number(row[4]) || 0,
      active: contentBool_(row[5]),
      roles: String(row[6] || ''),
      file: String(row[7] || '')
    });
  }
  return out;
}

function contentLocalFromIso_(value, timeZone) {
  const date = new Date(value);
  if (isNaN(date.getTime())) return '';
  return Utilities.formatDate(date, timeZone, "yyyy-MM-dd'T'HH:mm");
}

function contentLocalToIso_(value, timeZone) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  if (/[zZ]$/.test(raw) || /[+-]\d{2}:?\d{2}$/.test(raw)) {
    const parsed = new Date(raw);
    return isNaN(parsed.getTime()) ? '' : parsed.toISOString();
  }
  const match = raw.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?$/);
  if (!match) return '';
  const parts = match.slice(1).map(Number);
  const desired = Date.UTC(parts[0], parts[1] - 1, parts[2], parts[3], parts[4], parts[5] || 0);
  const check = new Date(desired);
  if (check.getUTCFullYear() !== parts[0] || check.getUTCMonth() !== parts[1] - 1 ||
      check.getUTCDate() !== parts[2] || check.getUTCHours() !== parts[3] ||
      check.getUTCMinutes() !== parts[4] || check.getUTCSeconds() !== (parts[5] || 0)) return '';
  let guess = new Date(desired);
  for (let i = 0; i < 3; i++) {
    const formatted = Utilities.formatDate(guess, timeZone, 'yyyy-MM-dd HH:mm:ss');
    const p = formatted.match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
    if (!p) return '';
    const actual = Date.UTC(Number(p[1]), Number(p[2]) - 1, Number(p[3]), Number(p[4]), Number(p[5]), Number(p[6]));
    const diff = desired - actual;
    if (!diff) break;
    guess = new Date(guess.getTime() + diff);
  }
  return guess.toISOString();
}

function getPortalContentSettings(token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  const settings = getContentSettings_();
  const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'UTC';
  return {
    ok: true,
    settings: {
      banner_text: String(settings.banner_text || ''),
      banner_type: String(settings.banner_type || 'info'),
      banner_active: contentBool_(settings.banner_active),
      maintenance_enabled: contentBool_(settings.maintenance_enabled),
      maintenance_message: String(settings.maintenance_message || ''),
      newyear_enabled: contentBool_(settings.newyear_enabled),
      newyear_start: contentLocalFromIso_(settings.newyear_start, timeZone),
      newyear_end: contentLocalFromIso_(settings.newyear_end, timeZone)
    },
    sections: getSectionsForAdmin_()
  };
}

function savePortalContentSettings(token, settingsJson) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  let input;
  try { input = JSON.parse(settingsJson || '{}'); } catch (e) { return { ok: false, error: 'Некорректные настройки' }; }
  if (!input || typeof input !== 'object') return { ok: false, error: 'Некорректные настройки' };
  const current = getContentSettings_();
  const next = Object.assign({}, current);
  const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'UTC';
  if (input.banner_text !== undefined) next.banner_text = String(input.banner_text || '').slice(0, 500);
  if (input.banner_type !== undefined) next.banner_type = String(input.banner_type || 'info').toLowerCase();
  if (['info', 'success', 'warning', 'danger'].indexOf(String(next.banner_type)) < 0) return { ok: false, error: 'Неизвестный тип баннера' };
  if (input.banner_active !== undefined) next.banner_active = contentBool_(input.banner_active);
  if (input.maintenance_enabled !== undefined) next.maintenance_enabled = contentBool_(input.maintenance_enabled);
  if (input.maintenance_message !== undefined) next.maintenance_message = String(input.maintenance_message || '').slice(0, 1000);
  if (!String(next.maintenance_message || '').trim()) next.maintenance_message = contentDefaults_().maintenance_message;
  if (input.newyear_enabled !== undefined) next.newyear_enabled = contentBool_(input.newyear_enabled);
  if (input.newyear_start !== undefined) {
    const iso = contentLocalToIso_(input.newyear_start, timeZone);
    if (!iso) return { ok: false, error: 'Некорректная дата начала 2027' };
    next.newyear_start = iso;
  }
  if (input.newyear_end !== undefined) {
    const iso = contentLocalToIso_(input.newyear_end, timeZone);
    if (!iso) return { ok: false, error: 'Некорректная дата окончания 2027' };
    next.newyear_end = iso;
  }
  if (contentBool_(next.newyear_enabled)) {
    const start = new Date(next.newyear_start).getTime();
    const end = new Date(next.newyear_end).getTime();
    if (!isFinite(start) || !isFinite(end) || start >= end) return { ok: false, error: 'Дата окончания 2027 должна быть позже даты начала' };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Сервер занят, попробуйте ещё раз' };
  try { saveContentSettingsValues_(next); } finally { lock.releaseLock(); }
  logAdmin_(admin.login, 'saveContentSettings', 'banner/maintenance/newyear');
  return { ok: true };
}

function savePortalSection(token, sectionJson) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  let input;
  try { input = JSON.parse(sectionJson || '{}'); } catch (e) { return { ok: false, error: 'Некорректные данные раздела' }; }
  if (!input || typeof input !== 'object') return { ok: false, error: 'Некорректные данные раздела' };
  const key = String(input.key || '').trim();
  const title = String(input.title || '').trim();
  const url = String(input.url || '').trim();
  const mode = String(input.mode || 'iframe').trim().toLowerCase();
  const roles = String(input.roles || '').trim();
  const file = String(input.file || '').trim();
  const order = Math.max(0, Number(input.order) || 0);
  const active = input.active === undefined ? true : contentBool_(input.active);
  if (!/^[a-zA-Z0-9_-]{1,80}$/.test(key)) return { ok: false, error: 'Ключ раздела: латиница, цифры, _ и -' };
  if (!title || title.length > 200) return { ok: false, error: 'Укажите название раздела' };
  if (url.length > 1000 || !/^(__page=[a-zA-Z0-9_-]+|https?:\/\/[^\s<>"']+|$)/i.test(url)) return { ok: false, error: 'Некорректный URL раздела' };
  if (['iframe', 'link'].indexOf(mode) < 0) return { ok: false, error: 'Режим должен быть iframe или link' };
  if (!/^[a-zA-Z0-9_-]{0,80}$/.test(file)) return { ok: false, error: 'Некорректное имя HTML-файла' };
  if (key.toLowerCase() === 'admin' && (!active || file !== 'Admin' || url !== '__page=admin' || !/(^|,)\s*admin\s*(,|$)/i.test(roles))) return { ok: false, error: 'Нельзя отключить раздел администрирования или потерять к нему доступ' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Сервер занят, попробуйте ещё раз' };
  try {
    const sh = ensureSectionsSheet_();
    const data = sh.getDataRange().getValues();
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim().toLowerCase() !== key.toLowerCase()) continue;
      sh.getRange(i + 1, 1, 1, 8).setValues([[key, title, url, mode, order, active, roles, file]]);
      found = true;
      break;
    }
    if (!found) sh.appendRow([key, title, url, mode, order, active, roles, file]);
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().put('sectionsGen', String(Date.now()), 3600); } catch (e) {}
  logAdmin_(admin.login, 'saveSection', key);
  return { ok: true };
}

function maintenanceEnabled_() {
  return contentBool_(getContentSettings_().maintenance_enabled);
}

function maintenanceMessage_() {
  return String(getContentSettings_().maintenance_message || contentDefaults_().maintenance_message);
}

function getPortalBanner() {
  const settings = getContentSettings_();
  const text = String(settings.banner_text || '').trim();
  const active = contentBool_(settings.banner_active) && !!text;
  return {
    ok: true,
    text: active ? text.slice(0, 500) : '',
    type: String(settings.banner_type || 'info'),
    maintenance: contentBool_(settings.maintenance_enabled),
    maintenanceMessage: String(settings.maintenance_message || contentDefaults_().maintenance_message)
  };
}

// ===================== SESSIONS =====================

function logout(token) {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
    if (sh) {
      const data = sh.getDataRange().getValues();
      const hash = hashToken_(token);
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][0]) === hash) sh.deleteRow(i + 1);
      }
      try { CacheService.getScriptCache().remove('sess:' + hash); } catch (e) {}
    }
  } catch (err) {}
  return { ok: true };
}

function validateToken_(token) {
  if (!token) return null;
  const hash = hashToken_(token);
  const cache = CacheService.getScriptCache();
  const ck = 'sess:' + hash;

  try {
    const c = cache.get(ck);
    if (c) {
      const obj = JSON.parse(c);
      if (obj && obj.exp && new Date(obj.exp) > new Date()) {
        return { login: obj.login, role: obj.role, shop: obj.shop };
      }
    }
  } catch (e) {}

  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return null;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;

  const finder = sh.getRange(2, 1, lastRow - 1, 1).createTextFinder(hash).findNext();
  if (!finder) return null;

  const row = finder.getRow();
  const data = sh.getRange(row, 1, 1, 9).getValues()[0];
  const exp = new Date(data[2]);
  const now = new Date();
  if (exp > now) {
    const result = { login: String(data[1]), role: String(data[3] || 'user'), shop: String(data[8] || '') };
    try {
      cache.put(ck, JSON.stringify({
        login: result.login, role: result.role, shop: result.shop, exp: exp.toISOString()
      }), 60);
    } catch (e) {}
    return result;
  }
  return null;
}

function ensureSessionsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SESSIONS_SHEET);
  if (!sh) sh = ss.insertSheet(SESSIONS_SHEET);
  const HDR = ['token', 'login', 'exp', 'role', 'created', 'userAgent', 'screen', 'ip', 'shop'];
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 9).setValues([HDR]);
  } else if (sh.getLastColumn() < 9) {
    const old = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const merged = HDR.map((h, i) => (old[i] ? old[i] : h));
    sh.getRange(1, 1, 1, 9).setValues([merged]);
  }
  return sh;
}

function countActiveSessions_(login) {
  const sh = ensureSessionsSheet_();
  const data = sh.getDataRange().getValues();
  const now = new Date();
  const want = String(login || '').trim().toLowerCase();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[1] || '').trim().toLowerCase() !== want) continue;
    if (new Date(row[2]) > now) count++;
  }
  return count;
}

function getWaitMinutesForLogin_(login) {
  const sh = ensureSessionsSheet_();
  const data = sh.getDataRange().getValues();
  const want = String(login || '').trim().toLowerCase();
  const now = new Date();
  let maxExp = null;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[1] || '').trim().toLowerCase() !== want) continue;
    const exp = new Date(row[2]);
    if (exp <= now) continue;
    if (!maxExp || exp > maxExp) maxExp = exp;
  }
  if (!maxExp) return 0;
  const diff = Math.ceil((maxExp - now) / 60000);
  return diff > 0 ? diff : 0;
}

function dropOldestSession_(login) {
  const sh = ensureSessionsSheet_();
  const data = sh.getDataRange().getValues();
  const want = String(login || '').trim().toLowerCase();
  const now = new Date();
  let oldestIdx = -1, oldestExp = null;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[1] || '').trim().toLowerCase() !== want) continue;
    const exp = new Date(row[2]);
    if (exp <= now) continue;
    if (oldestIdx === -1 || exp < oldestExp) { oldestIdx = i + 1; oldestExp = exp; }
  }
  if (oldestIdx > 0) sh.deleteRow(oldestIdx);
}

function saveSession_(token, login, role, deviceInfo, shop) {
  const sh = ensureSessionsSheet_();
  const now = new Date();
  const di = deviceInfo || {};
  sh.appendRow([
    hashToken_(token), login,
    new Date(now.getTime() + getTtlMin_(role) * 60000), role, now,
    String(di.userAgent || '').substring(0, 250),
    String(di.screen || ''), String(di.ip || ''),
    String(shop || '')
  ]);
}

function heartbeat(token) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return { ok: false };
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { ok: false };
  const hash = hashToken_(token);
  const finder = sh.getRange(2, 1, lastRow - 1, 1).createTextFinder(hash).findNext();
  if (!finder) return { ok: false };
  const row = finder.getRow();
  const data = sh.getRange(row, 1, 1, 9).getValues()[0];
  const exp = new Date(data[2]);
  const now = new Date();
  if (exp <= now) return { ok: false };
  if (maintenanceEnabled_() && String(data[3] || 'user').toLowerCase() !== 'admin') return { ok: false, error: maintenanceMessage_(), maintenance: true };
  const ttl = getTtlMin_(String(data[3] || 'user'));
  sh.getRange(row, 3).setValue(new Date(now.getTime() + ttl * 60000));
  return { ok: true };
}

function extendSession(token) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return { ok: false };
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { ok: false };
  const hash = hashToken_(token);
  const finder = sh.getRange(2, 1, lastRow - 1, 1).createTextFinder(hash).findNext();
  if (!finder) return { ok: false };
  const row = finder.getRow();
  const data = sh.getRange(row, 1, 1, 9).getValues()[0];
  const exp = new Date(data[2]);
  const now = new Date();
  if (exp <= now) return { ok: false };
  const ttl = getTtlMin_(String(data[3] || 'user'));
  sh.getRange(row, 3).setValue(new Date(now.getTime() + ttl * 60000));
  return { ok: true, ttlMin: ttl };
}

function cleanupSessions_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SESSIONS_SHEET);
  if (sh) {
    const data = sh.getDataRange().getValues();
    const now = new Date();
    const maxAge = 12 * 60 * 60 * 1000;
    for (let i = data.length - 1; i >= 1; i--) {
      const exp = new Date(data[i][2]);
      const created = new Date(data[i][4]);
      if (exp <= now || (now - created) > maxAge) {
        sh.deleteRow(i + 1);
      }
    }
  }
  const cutoff = new Date(Date.now() - 90 * 24 * 3600 * 1000);
  ['login_attempts', 'login_success', 'admin_log', 'page_visits', 'ai_log'].forEach(function (name) {
    const s = ss.getSheetByName(name);
    if (!s) return;
    const d = s.getDataRange().getValues();
    for (let i = d.length - 1; i >= 1; i--) {
      const ts = new Date(d[i][0]);
      if (ts < cutoff) s.deleteRow(i + 1);
    }
  });
}

// ===================== LOGINS =====================

function ensureLoginsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('logins');
  if (!sh) sh = ss.insertSheet('logins');
  const HDR = ['login', 'last_login', 'login_count', 'last_ip', 'last_userAgent', 'last_screen', 'last_shop'];
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 7).setValues([HDR]);
    sh.getRange(1, 1, 1, 7).setFontWeight('bold');
  } else if (sh.getLastColumn() < 7) {
    const old = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const merged = HDR.map((h, i) => (old[i] ? old[i] : h));
    sh.getRange(1, 1, 1, 7).setValues([merged]);
    sh.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  return sh;
}

function recordLogin_(login, deviceInfo, shop) {
  try { recordSuccessfulLogin_(login, shop); } catch (err) {}
  const sh = ensureLoginsSheet_();
  const data = sh.getDataRange().getValues();
  const want = String(login || '').trim().toLowerCase();
  const now = new Date();
  const di = deviceInfo || {};
  const rowVals = [now, null, String(di.ip || ''), String(di.userAgent || '').substring(0, 250), String(di.screen || ''), String(shop || '')];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[0] || '').trim().toLowerCase() !== want) continue;
    rowVals[1] = Number(row[2] || 0) + 1;
    sh.getRange(i + 1, 2, 1, 6).setValues([rowVals]);
    return;
  }
  sh.appendRow([login, now, 1, rowVals[2], rowVals[3], rowVals[4], rowVals[5]]);
}

function ensureLoginAttemptsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('login_attempts');
  if (!sh) sh = ss.insertSheet('login_attempts');
  const HDR = ['timestamp', 'login', 'type', 'reason', 'ip', 'userAgent', 'shop'];
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 7).setValues([HDR]);
    sh.getRange(1, 1, 1, 7).setFontWeight('bold');
  } else if (sh.getLastColumn() < 7) {
    const old = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const merged = HDR.map((h, i) => (old[i] ? old[i] : h));
    sh.getRange(1, 1, 1, 7).setValues([merged]);
    sh.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  return sh;
}

function ensureLoginSuccessSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOGIN_SUCCESS_SHEET);
  if (!sh) sh = ss.insertSheet(LOGIN_SUCCESS_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 3).setValues([['timestamp', 'login', 'shop']]);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
  } else if (sh.getLastColumn() < 3) {
    const old = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const merged = ['timestamp', 'login', 'shop'].map((h, i) => old[i] || h);
    sh.getRange(1, 1, 1, 3).setValues([merged]);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  return sh;
}

function recordSuccessfulLogin_(login, shop) {
  const sh = ensureLoginSuccessSheet_();
  sh.appendRow([new Date(), String(login || '').trim(), String(shop || '').trim()]);
}

function recordFailedLogin_(login, reason, deviceInfo) {
  const sh = ensureLoginAttemptsSheet_();
  const di = deviceInfo || {};
  sh.appendRow([new Date(), login, 'fail', reason, String(di.ip || ''), String(di.userAgent || '').substring(0, 250), getShopForLogin_(login)]);
}
// ===================== ADMIN: USERS =====================

function getUsers(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) return { ok: false, error: 'Лист users не найден' };
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const colShop   = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], 0);
  const colLogin  = findColLike_(headers, ['login', 'логин'], 1);
  const colHash   = findColLike_(headers, ['hash', 'хеш', 'пароль', 'password'], 2);
  const colSalt   = findColLike_(headers, ['salt', 'соль'], 3);
  const colActive = findColLike_(headers, ['active', 'активен'], 4);
  const colRole   = findColLike_(headers, ['role', 'роль'], 5);

  const loginsMap = {};
  const logSh = SpreadsheetApp.getActive().getSheetByName('logins');
  if (logSh && logSh.getLastRow() > 1) {
    const ld = logSh.getDataRange().getValues();
    for (let i = 1; i < ld.length; i++) {
      const l = String(ld[i][0] || '').trim().toLowerCase();
      if (l) loginsMap[l] = { count: Number(ld[i][2] || 0), last: ld[i][1] };
    }
  }

  const users = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const login = String(row[colLogin] || '').trim();
    if (!login) continue;
    const storedHash = String(row[colHash] || '').trim();
    const salt = String(row[colSalt] || '').trim();
    const isRealHash = salt && salt !== '...' && storedHash.length === 64 && /^[0-9a-f]+$/i.test(storedHash);
    const li = loginsMap[login.toLowerCase()] || { count: 0, last: null };
    users.push({
      shop: String(row[colShop] || '').trim(),
      login: login,
      active: row[colActive] === true || String(row[colActive]).trim().toLowerCase() === 'true' || row[colActive] === 1,
      role: String(row[colRole] || 'user').trim() || 'user',
      plain: !isRealHash && !!storedHash,
      login_count: li.count,
      last_login: li.last ? new Date(li.last).toLocaleString('ru-RU') : '—'
    });
  }
  return { ok: true, users: users };
}

function addUser(login, password, role, shop, token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  login = String(login || '').trim();
  if (!/^[a-zA-Z0-9._-]{3,30}$/.test(login)) return { ok: false, error: 'Логин: 3–30 символов, латиница, цифры, . _ -' };
  if (!password || String(password).length < 4) return { ok: false, error: 'Пароль мин. 4 символа' };
  role = (String(role || 'user').toLowerCase() === 'admin') ? 'admin' : 'user';
  shop = String(shop || '').trim();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Сервер занят' };
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
    if (!sh) return { ok: false, error: 'Лист users не найден' };
    const data = sh.getDataRange().getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());
    const colLogin = findColLike_(headers, ['login', 'логин'], 0);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][colLogin] || '').trim().toLowerCase() === login.toLowerCase()) {
        return { ok: false, error: 'Такой логин уже существует' };
      }
    }
    const pair = makeHash_(password);
    const colShopH = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], 0);
    const colHashH = findColLike_(headers, ['hash', 'хеш', 'пароль', 'password'], 1);
    const colSaltH = findColLike_(headers, ['salt', 'соль'], 2);
    const colActiveH = findColLike_(headers, ['active', 'активен'], 3);
    const colRoleH = findColLike_(headers, ['role', 'роль'], 4);
    const maxCol = Math.max(colShopH, colLogin, colHashH, colSaltH, colActiveH, colRoleH) + 1;
    const rowArr = new Array(maxCol).fill('');
    rowArr[colShopH] = shop;
    rowArr[colLogin] = login;
    rowArr[colHashH] = pair.hash;
    rowArr[colSaltH] = pair.salt;
    rowArr[colActiveH] = true;
    rowArr[colRoleH] = role;
    sh.appendRow(rowArr);
    logAdmin_(admin.login, 'addUser', login + ' (' + role + ')' + (shop ? ' @ ' + shop : ''));
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function toggleUser(login, token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  if (String(login || '').trim().toLowerCase() === String(admin.login || '').trim().toLowerCase()) {
    return { ok: false, error: 'Нельзя отключить собственный аккаунт' };
  }
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) return { ok: false, error: 'Лист users не найден' };
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const colLogin = findColLike_(headers, ['login', 'логин'], 0);
  const colActive = findColLike_(headers, ['active', 'активен'], 3);
  if (colLogin < 0 || colActive < 0) return { ok: false, error: 'Колонки не найдены' };
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colLogin] || '').trim().toLowerCase() === login.toLowerCase()) {
      const current = data[i][colActive];
      const newVal = !(current === true || String(current).trim().toLowerCase() === 'true' || current === 1);
      sh.getRange(i + 1, colActive + 1).setValue(newVal);
      logAdmin_(admin.login, 'toggleUser', login + ' → ' + (newVal ? 'включён' : 'отключён'));
      return { ok: true, active: newVal };
    }
  }
  return { ok: false, error: 'Пользователь не найден' };
}

function updateUser(login, newShop, newRole, token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) return { ok: false, error: 'Лист users не найден' };
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const colLogin = findColLike_(headers, ['login', 'логин'], 0);
  const colShop = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], 0);
  const colRole = findColLike_(headers, ['role', 'роль'], 4);
  const newRoleNorm = (String(newRole || 'user').toLowerCase() === 'admin') ? 'admin' : 'user';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colLogin] || '').trim().toLowerCase() === login.toLowerCase()) {
      if (colShop >= 0 && colShop !== colLogin) sh.getRange(i + 1, colShop + 1).setValue(newShop || '');
      if (colRole >= 0) sh.getRange(i + 1, colRole + 1).setValue(newRoleNorm);
      logAdmin_(admin.login, 'updateUser', login + ' shop=' + (newShop||'') + ' role=' + newRoleNorm);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Пользователь не найден' };
}

function resetPassword(login, newPassword, token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  if (!newPassword || String(newPassword).length < 4) return { ok: false, error: 'Пароль слишком короткий (мин. 4)' };
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) return { ok: false, error: 'Лист users не найден' };
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const colLogin = findColLike_(headers, ['login', 'логин'], 0);
  const colHash = findColLike_(headers, ['hash', 'хеш', 'пароль', 'password'], 1);
  const colSalt = findColLike_(headers, ['salt', 'соль'], 2);
  if (colLogin < 0) return { ok: false, error: 'Колонка login не найдена' };
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colLogin] || '').trim().toLowerCase() === login.toLowerCase()) {
      const salt = Utilities.getUuid();
      const hash = hashPassword_(newPassword, salt);
      if (colHash >= 0) sh.getRange(i + 1, colHash + 1).setValue(hash);
      if (colSalt >= 0) sh.getRange(i + 1, colSalt + 1).setValue(salt);
      logAdmin_(admin.login, 'resetPassword', login);

      const sess = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
      if (sess) {
        const sd = sess.getDataRange().getValues();
        const cache = CacheService.getScriptCache();
        for (let j = sd.length - 1; j >= 1; j--) {
          if (String(sd[j][1] || '').trim().toLowerCase() === login.toLowerCase()) {
            const h2 = String(sd[j][0]);
            sess.deleteRow(j + 1);
            try { cache.remove('sess:' + h2); } catch (e) {}
          }
        }
      }
      logAdmin_(admin.login, 'resetPassword+logoutAll', login);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Пользователь не найден' };
}

function revealPassword(login, token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) return { ok: false, error: 'Лист users не найден' };
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const colLogin = findColLike_(headers, ['login', 'логин'], 0);
  const colHash = findColLike_(headers, ['hash', 'хеш', 'пароль', 'password'], 1);
  const colSalt = findColLike_(headers, ['salt', 'соль'], 2);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colLogin] || '').trim().toLowerCase() !== login.toLowerCase()) continue;
    const storedHash = String(data[i][colHash] || '').trim();
    const salt = String(data[i][colSalt] || '').trim();
    const isRealHash = salt && salt !== '...' && storedHash.length === 64 && /^[0-9a-f]+$/i.test(storedHash);
    if (isRealHash) {
      return { ok: false, error: 'Пароль защищён (хеширован). Восстановить нельзя — используйте «Сбросить пароль».' };
    }
    return { ok: true, password: storedHash, plain: true };
  }
  return { ok: false, error: 'Пользователь не найден' };
}

function getActiveSessions(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return { ok: false, error: 'Лист sessions не найден' };
  const data = sh.getDataRange().getValues();
  const now = new Date();
  const sessions = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const exp = new Date(row[2]);
    if (exp > now) {
      sessions.push({
        tokenHash: String(row[0]), login: String(row[1]), exp: exp.toISOString(),
        role: String(row[3] || 'user'),
        created: row[4] ? new Date(row[4]).toISOString() : '',
        userAgent: String(row[5] || '').substring(0, 100),
        screen: String(row[6] || ''), ip: String(row[7] || ''),
        shop: String(row[8] || '')
      });
    }
  }
  return { ok: true, sessions: sessions };
}

function forceLogout(tokenHash, token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return { ok: true };
  const data = sh.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === tokenHash) {
      const login = String(data[i][1] || '');
      sh.deleteRow(i + 1);
      try { CacheService.getScriptCache().remove('sess:' + tokenHash); } catch (e) {}
      logAdmin_(admin.login, 'forceLogout', login);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Сессия не найдена' };
}

function logoutAllForLogin(login, token) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (!sh) return { ok: true, count: 0 };
  const data = sh.getDataRange().getValues();
  const want = String(login || '').trim().toLowerCase();
  let count = 0;
  const cache = CacheService.getScriptCache();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][1] || '').trim().toLowerCase() === want) {
      const hash = String(data[i][0]);
      sh.deleteRow(i + 1);
      try { cache.remove('sess:' + hash); } catch (e) {}
      count++;
    }
  }
  if (count) logAdmin_(admin.login, 'logoutAll', login + ' (' + count + ' сессий)');
  return { ok: true, count: count };
}

function getLoginLogs(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName('login_attempts');
  if (!sh) return { ok: true, rows: [] };
  const data = sh.getDataRange().getValues();
  const rows = [];
  for (let i = data.length - 1; i >= 1 && rows.length < 50; i--) {
    rows.push({
      ts: data[i][0] ? new Date(data[i][0]).toLocaleString('ru-RU') : '',
      login: String(data[i][1] || ''),
      reason: String(data[i][3] || ''),
      ip: String(data[i][4] || ''),
      shop: String(data[i][6] || '')
    });
  }
  return { ok: true, rows: rows };
}

function getSuccessLogs(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName('logins');
  if (!sh) return { ok: true, rows: [] };
  const data = sh.getDataRange().getValues();
  const rows = [];
  for (let i = data.length - 1; i >= 1 && rows.length < 50; i--) {
    rows.push({
      ts: data[i][1] ? new Date(data[i][1]).toLocaleString('ru-RU') : '',
      login: String(data[i][0] || ''),
      count: Number(data[i][2] || 0),
      ip: String(data[i][3] || ''),
      shop: String(data[i][6] || '')
    });
  }
  return { ok: true, rows: rows };
}

function getAdminStats(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const now = new Date();
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());

  let activeSessions = 0;
  const sessSh = SpreadsheetApp.getActive().getSheetByName(SESSIONS_SHEET);
  if (sessSh) {
    const d = sessSh.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) if (new Date(d[i][2]) > now) activeSessions++;
  }

  let loginsToday = 0;
  const logSh = SpreadsheetApp.getActive().getSheetByName('logins');
  if (logSh) {
    const d = logSh.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) if (d[i][1] && new Date(d[i][1]) >= todayStart) loginsToday++;
  }

  let failsToday = 0;
  const attSh = SpreadsheetApp.getActive().getSheetByName('login_attempts');
  if (attSh) {
    const d = attSh.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) if (d[i][0] && new Date(d[i][0]) >= todayStart) failsToday++;
  }

  return { ok: true, activeSessions, loginsToday, failsToday };
}

function getAnalytics(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const ss = SpreadsheetApp.getActive();

  const logSh = ss.getSheetByName('logins');
  const logData = logSh && logSh.getLastRow() > 1 ? logSh.getDataRange().getValues() : [];
  const daysMap = {};
  const now = new Date();
  for (let i = 30; i >= 0; i--) {
    const d = new Date(now); d.setDate(d.getDate() - i);
    const key = d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
    daysMap[key] = 0;
  }
  for (let i = 1; i < logData.length; i++) {
    const ts = logData[i][1];
    if (!ts) continue;
    const d = new Date(ts);
    const key = d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
    if (daysMap.hasOwnProperty(key)) daysMap[key]++;
  }
  const dates = Object.keys(daysMap).sort();
  const dayCounts = dates.map(k => daysMap[k]);

  const hours = new Array(24).fill(0);
  const allTimeSources = [];
  if (logSh && logData.length > 1) {
    for (let i = 1; i < logData.length; i++) {
      const ts = logData[i][1];
      if (ts && (Date.now() - new Date(ts).getTime()) < 7 * 86400000) allTimeSources.push(new Date(ts));
    }
  }
  const attSh = ss.getSheetByName('login_attempts');
  const attData = attSh && attSh.getLastRow() > 1 ? attSh.getDataRange().getValues() : [];
  for (let i = 1; i < attData.length; i++) {
    const ts = attData[i][0];
    if (ts && (Date.now() - new Date(ts).getTime()) < 7 * 86400000) allTimeSources.push(new Date(ts));
  }
  allTimeSources.forEach(d => { hours[d.getHours()]++; });

  const usersSh = ss.getSheetByName(USERS_SHEET);
  const usersData = usersSh && usersSh.getLastRow() > 1 ? usersSh.getDataRange().getValues() : [];
  const headers = usersData.length ? usersData[0].map(h => String(h||'').trim().toLowerCase()) : [];
  const colRole = findColLike_(headers, ['role', 'роль'], 4);
  const roleMap = {};
  for (let i = 1; i < usersData.length; i++) {
    const r = String(usersData[i][colRole] || 'user').trim() || 'user';
    roleMap[r] = (roleMap[r] || 0) + 1;
  }

  const colLogin = findColLike_(headers, ['login', 'логин'], 0);
  const colShop = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], -1);
  const loginToShop = {};
  if (colLogin >= 0) {
    for (let i = 1; i < usersData.length; i++) {
      const l = String(usersData[i][colLogin] || '').trim().toLowerCase();
      const s = colShop >= 0 ? String(usersData[i][colShop] || '').trim() : '';
      if (l) loginToShop[l] = s || '(без магазина)';
    }
  }
  const shopErrors = {};
  for (let i = 1; i < attData.length; i++) {
    const l = String(attData[i][1] || '').trim().toLowerCase();
    const shop = loginToShop[l] || '(неизвестно)';
    shopErrors[shop] = (shopErrors[shop] || 0) + 1;
  }
  const topShops = Object.entries(shopErrors).sort((a,b) => b[1] - a[1]).slice(0, 10);

  return {
    ok: true,
    days: { labels: dates.map(d => d.slice(5)), counts: dayCounts },
    hours: { labels: Array.from({length:24},(_,i)=>i+':00'), counts: hours },
    roles: { labels: Object.keys(roleMap), counts: Object.values(roleMap) },
    topShops: { labels: topShops.map(x=>x[0]), counts: topShops.map(x=>x[1]) }
  };
}
// ===================== PASSWORD HASHING =====================

function hashPassword_(password, salt) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + ':' + salt, Utilities.Charset.UTF_8);
  return raw.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

function makeHash_(password) {
  const salt = Utilities.getUuid();
  return { salt, hash: hashPassword_(password, salt) };
}

// ===================== DIGEST / BACKUP / TRIGGERS =====================

function digestEscapeHtml_(value) {
  return String(value === null || value === undefined ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function digestZonedMidnight_(key, timeZone) {
  const parts = key.split('-').map(Number);
  const desired = Date.UTC(parts[0], parts[1] - 1, parts[2], 0, 0, 0);
  let guess = new Date(desired);
  for (let i = 0; i < 3; i++) {
    const formatted = Utilities.formatDate(guess, timeZone, 'yyyy-MM-dd HH:mm:ss');
    const match = formatted.match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
    if (!match) break;
    const actual = Date.UTC(
      Number(match[1]), Number(match[2]) - 1, Number(match[3]),
      Number(match[4]), Number(match[5]), Number(match[6])
    );
    const diff = desired - actual;
    if (!diff) break;
    guess = new Date(guess.getTime() + diff);
  }
  return guess;
}

function digestPeriod_(ss, now) {
  const timeZone = ss.getSpreadsheetTimeZone() || 'UTC';
  const todayKey = Utilities.formatDate(now, timeZone, 'yyyy-MM-dd');
  const parts = todayKey.split('-').map(Number);
  const yesterday = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] - 1));
  const yesterdayKey = yesterday.getUTCFullYear() + '-' +
    String(yesterday.getUTCMonth() + 1).padStart(2, '0') + '-' +
    String(yesterday.getUTCDate()).padStart(2, '0');
  return {
    start: digestZonedMidnight_(yesterdayKey, timeZone),
    end: digestZonedMidnight_(todayKey, timeZone),
    label: yesterdayKey.split('-').reverse().join('.'),
    timeZone: timeZone
  };
}

function digestInPeriod_(value, period) {
  if (!value) return false;
  const time = new Date(value).getTime();
  return isFinite(time) && time >= period.start.getTime() && time < period.end.getTime();
}

function reportDateKeyValid_(key) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) return false;
  const parts = key.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  return date.getUTCFullYear() === parts[0] && date.getUTCMonth() === parts[1] - 1 && date.getUTCDate() === parts[2];
}

function reportShiftDateKey_(key, days) {
  const parts = key.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + days));
  return date.getUTCFullYear() + '-' + String(date.getUTCMonth() + 1).padStart(2, '0') + '-' + String(date.getUTCDate()).padStart(2, '0');
}

function getShopReport(token, startDate, endDate) {
  const admin = requireAdmin_(token);
  if (!admin) return { ok: false, error: 'Нет доступа' };
  const ss = SpreadsheetApp.getActive();
  const timeZone = ss.getSpreadsheetTimeZone() || 'UTC';
  let startKey = String(startDate || '').trim();
  let endKey = String(endDate || '').trim();
  if (!startKey && !endKey) {
    const todayKey = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    startKey = reportShiftDateKey_(todayKey, -1);
    endKey = startKey;
  } else if (!startKey || !endKey) {
    return { ok: false, error: 'Укажите обе даты периода' };
  }
  if (!reportDateKeyValid_(startKey) || !reportDateKeyValid_(endKey)) return { ok: false, error: 'Некорректная дата периода' };
  if (startKey > endKey) return { ok: false, error: 'Дата начала не может быть позже даты окончания' };
  const period = {
    start: digestZonedMidnight_(startKey, timeZone),
    end: digestZonedMidnight_(reportShiftDateKey_(endKey, 1), timeZone)
  };

  const stats = Object.create(null);
  const allTimeStats = Object.create(null);
  const loginToShop = Object.create(null);
  function updateLastDate(current, value) {
    if (!value) return current;
    const date = new Date(value);
    if (!isFinite(date.getTime())) return current;
    return !current || date.getTime() > current.getTime() ? date : current;
  }
  function ensureShop(value) {
    const shop = String(value || '').trim() || 'Магазин не указан';
    if (!stats[shop]) stats[shop] = {
      shop: shop, success: 0, fail: 0, lastPeriod: null
    };
    return stats[shop];
  }
  function ensureAllTimeShop(value) {
    const shop = String(value || '').trim() || 'Магазин не указан';
    if (!allTimeStats[shop]) allTimeStats[shop] = { shop: shop, total: 0, last: null };
    return allTimeStats[shop];
  }
  function shopForLogin(login, explicitShop) {
    const explicit = String(explicitShop || '').trim();
    if (explicit) return explicit;
    return loginToShop[String(login || '').trim().toLowerCase()] || 'Магазин не указан';
  }

  const usersSh = ss.getSheetByName(USERS_SHEET);
  const usersData = usersSh && usersSh.getLastRow() > 0 ? usersSh.getDataRange().getValues() : [];
  const headers = usersData.length ? usersData[0].map(h => String(h || '').trim().toLowerCase()) : [];
  const colLogin = findColLike_(headers, ['login', 'логин'], -1);
  const colShop = findColLike_(headers, ['магазин', 'подразделение', 'shop', 'store'], -1);
  if (usersData.length && colShop >= 0) {
    for (let i = 1; i < usersData.length; i++) {
      const shop = String(usersData[i][colShop] || '').trim();
      ensureShop(shop);
      if (colLogin >= 0 && shop) loginToShop[String(usersData[i][colLogin] || '').trim().toLowerCase()] = shop;
    }
  }

  let failCount = 0;
  const attSh = ss.getSheetByName('login_attempts');
  if (attSh) {
    const data = attSh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (!digestInPeriod_(data[i][0], period)) continue;
      if (String(data[i][2] || 'fail').toLowerCase() !== 'fail') continue;
      ensureShop(shopForLogin(data[i][1], data[i][6])).fail++;
      failCount++;
    }
  }

  const successRows = [];
  const allSuccessRows = [];
  const successSh = ss.getSheetByName(LOGIN_SUCCESS_SHEET);
  if (successSh && successSh.getLastRow() > 1) {
    const data = successSh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const row = { login: data[i][1], shop: data[i][2], timestamp: data[i][0] };
      allSuccessRows.push(row);
      if (digestInPeriod_(row.timestamp, period)) successRows.push(row);
    }
  }
  let usedLegacy = false;
  let allTimePartial = false;
  const logSh = ss.getSheetByName('logins');
  const loginData = logSh ? logSh.getDataRange().getValues() : [];
  const allTimeLogins = Object.create(null);
  if (logSh) {
    const periodLogins = Object.create(null);
    successRows.forEach(row => {
      periodLogins[String(row.login || '').trim().toLowerCase()] = true;
    });
    for (let i = 1; i < loginData.length; i++) {
      const login = String(loginData[i][0] || '').trim();
      const loginKey = login.toLowerCase();
      const allTimeRow = ensureAllTimeShop(shopForLogin(login, loginData[i][6]));
      const count = Number(loginData[i][2] || 0);
      if (isFinite(count) && count > 0) {
        allTimeRow.total += count;
        allTimeLogins[loginKey] = true;
      }
      allTimeRow.last = updateLastDate(allTimeRow.last, loginData[i][1]);
      if (!digestInPeriod_(loginData[i][1], period)) continue;
      if (periodLogins[loginKey]) continue;
      successRows.push({ login: login, shop: loginData[i][6], timestamp: loginData[i][1] });
      periodLogins[loginKey] = true;
      usedLegacy = true;
    }
  }

  allSuccessRows.forEach(row => {
    const loginKey = String(row.login || '').trim().toLowerCase();
    const allTimeRow = ensureAllTimeShop(shopForLogin(row.login, row.shop));
    allTimeRow.last = updateLastDate(allTimeRow.last, row.timestamp);
    if (!allTimeLogins[loginKey]) {
      allTimeRow.total++;
      allTimePartial = true;
    }
  });

  successRows.forEach(row => {
    const statsRow = ensureShop(shopForLogin(row.login, row.shop));
    statsRow.success++;
    statsRow.lastPeriod = updateLastDate(statsRow.lastPeriod, row.timestamp);
  });

  function formatReportDate(value) {
    return value ? Utilities.formatDate(value, timeZone, 'dd.MM.yyyy HH:mm') : '';
  }
  const shops = Object.keys(stats).map(key => {
    const row = stats[key];
    const allTime = allTimeStats[row.shop];
    return {
      shop: row.shop,
      success: row.success,
      fail: row.fail,
      total: row.success + row.fail,
      lastLogin: formatReportDate(row.lastPeriod),
      allTimeTotal: allTime ? allTime.total : 0,
      allTimeLastLogin: allTime ? formatReportDate(allTime.last) : ''
    };
  }).sort((a, b) => a.shop < b.shop ? -1 : a.shop > b.shop ? 1 : 0);
  const withoutLogins = shops.filter(row => row.success === 0).map(row => row.shop);
  return {
    ok: true,
    period: { start: startKey, end: endKey, timeZone: timeZone },
    shops: shops,
    withoutLogins: withoutLogins,
    legacy: usedLegacy,
    allTimePartial: allTimePartial,
    totals: { success: successRows.length, fail: failCount, total: successRows.length + failCount }
  };
}

function sendDailyDigest_() {
  try {
    const ss = SpreadsheetApp.getActive();
    const period = digestPeriod_(ss, new Date());
    const attSh = ss.getSheetByName('login_attempts');
    let failCount = 0;
    if (attSh) {
      const d = attSh.getDataRange().getValues();
      for (let i = 1; i < d.length; i++) {
        if (!digestInPeriod_(d[i][0], period)) continue;
        if (String(d[i][2] || 'fail').toLowerCase() === 'fail') failCount++;
      }
    }

    const successSh = ss.getSheetByName(LOGIN_SUCCESS_SHEET);
    const successRows = [];
    if (successSh && successSh.getLastRow() > 1) {
      const d = successSh.getDataRange().getValues();
      for (let i = 1; i < d.length; i++) {
        if (digestInPeriod_(d[i][0], period)) successRows.push({ shop: String(d[i][2] || '').trim() });
      }
    }

    let usedLegacy = false;
    if (!successRows.length) {
      const logSh = ss.getSheetByName('logins');
      if (logSh) {
        const d = logSh.getDataRange().getValues();
        for (let i = 1; i < d.length; i++) {
          if (!digestInPeriod_(d[i][1], period)) continue;
          successRows.push({ shop: String(d[i][6] || '').trim() });
        }
        usedLegacy = successRows.length > 0;
      }
    }

    const shopCounts = Object.create(null);
    successRows.forEach(row => {
      const shop = row.shop || 'Магазин не указан';
      shopCounts[shop] = (shopCounts[shop] || 0) + 1;
    });
    const shops = Object.keys(shopCounts).map(shop => ({ shop: shop, count: shopCounts[shop] }))
      .sort((a, b) => b.count - a.count || (a.shop < b.shop ? -1 : a.shop > b.shop ? 1 : 0));
    const subject = 'Дайджест портала ПАТИО — за ' + period.label;
    const shopList = shops.length ?
      '<h3>Магазины с успешными входами</h3><ul>' + shops.map(row =>
        '<li><b>' + digestEscapeHtml_(row.shop) + '</b> — ' + row.count + '</li>'
      ).join('') + '</ul>' :
      '<p>Успешных входов за период не было.</p>';
    const body = '<h2>Дайджест портала ПАТИО</h2>' +
      '<p>Период: <b>' + digestEscapeHtml_(period.label) + '</b> (' + digestEscapeHtml_(period.timeZone) + ')</p>' +
      '<ul><li>Успешных входов: <b>' + successRows.length + '</b></li>' +
      '<li>Неудачных попыток: <b>' + failCount + '</b></li>' +
      '<li>Магазинов с входами: <b>' + shops.length + '</b></li></ul>' +
      shopList +
      (usedLegacy ? '<p><small>Для части истории использованы последние записи пользователей из старого журнала.</small></p>' : '');
    MailApp.sendEmail({ to: DIGEST_EMAIL, subject: subject, htmlBody: body });
  } catch (err) {
    Logger.log('Digest error: ' + err);
  }
}

function backupUsers_() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(USERS_SHEET);
    if (!sh) return;
    const name = 'users_backup_' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd');
    if (ss.getSheetByName(name)) return;
    sh.copyTo(ss).setName(name).hideSheet();
    const keep = 30;
    const sheets = ss.getSheets().filter(function (s) { return s.getName().indexOf('users_backup_') === 0; });
    sheets.sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; });
    while (sheets.length > keep) { ss.deleteSheet(sheets.shift()); }
  } catch (err) {}
}

function installTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    const fn = triggers[i].getHandlerFunction();
    if (fn === 'cleanupSessions_' || fn === 'sendDailyDigest_' || fn === 'backupUsers_') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('cleanupSessions_').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('sendDailyDigest_').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('backupUsers_').timeBased().everyDays(1).atHour(3).create();
}

function runCleanupOnce() {
  cleanupSessions_();
  try { Logger.log('Очистка выполнена'); } catch (e) {}
}

function runInstallTriggers() { installTriggers_(); }

// ===================== ASSISTANT =====================

function setupAssistantKeyOnce() {
  const has = !!PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  return has ? 'Ключ уже сохранён в ScriptProperties' : 'Ключ НЕ задан — добавьте GEMINI_API_KEY в Свойствах скрипта';
}

function getStaticKB_() {
  return [
    { t: 'Навигация по порталу', tags: 'разделы где найти портал', text:
      'Контроль (Dashboard) — мониторинг ошибок и сроков по магазинам. Акт — генератор акта проверки качества. НРП — образцы актов неремонтопригодности по брендам. Инструкции — база знаний СМ (документы по логистике, программам, документообороту). ТО — проверка срока техобслуживания по программе «Защита+». 911 — сценарий установки и подключения. Лояльность — программа лояльности. Необслуживаемый товар — соответствующий раздел.' },
    { t: '911: фасады после замены', tags: '911 фасад замена монтаж идентичная модель', text:
      'Фасад НЕ устанавливаем, если покупателю произвели замену техники на новую модель, не равную возвращённой. Устанавливаем, если техника возвращена после ремонта (та же модель) или замена на идентичную возвращённой модели.' },
    { t: '911: транспортировочные болты', tags: '911 болты стиральная машина авр', text:
      'Клиент обязан предоставить транспортировочные болты. При отсутствии — запись в АВР: «Транспортировочные болты отсутствуют. Клиент предупреждён о возможных повреждениях при перевозке».' },
    { t: '911: дефект не подтверждён', tags: '911 дефект не подтвержден повторный монтаж', text:
      'Если дефект не подтверждён в АСЦ, монтаж не выполняется — услуга оказана в полном объёме. Для повторного подключения требуется новая услуга установки.' },
    { t: '911: Защита+ в первый год', tags: '911 защита+ первый год выезд механические повреждения', text:
      'Выезд по «Защите+» в первый год возможен при механических повреждениях, залитии, инородных предметах — только если устранение на месте невозможно. Требуется доставка в АСЦ и обратно.' },
    { t: 'Сервис-зона Дубовляны', tags: '911 дубовляны сервис зона стиральная', text:
      'Сервис-зона Дубовляны самостоятельно монтирует/демонтирует отдельностоящие СМА/ПММ в Минске и области. В описании заявки обязательно указывать: «Замена на аналогичную/идентичную модель по гарантии — требуется навесить фасад».' },
    { t: 'ТО: интервалы по договору 2.1.2', tags: 'то интервал срок 12 6 месяцев защита+', text:
      'ТО раз в 12 месяцев: телевизоры, мониторы, ноутбуки, компьютеры, холодильники, морозильники, водонагреватели, лари, электроплиты, духовые шкафы, встраиваемые СВЧ, варочные поверхности, швейные машины, встраиваемые холодильники и морозильники. ТО раз в 6 месяцев: большинство остальной техники — пылесосы, микроволновки, смартфоны, телефоны, кофеварки, утюги, фены, блендеры, мультиварки, телевизоры плазменные (12 мес) и др. Кофемашины — отдельные условия (уточнять в договоре).' },
    { t: 'НРП: HAIER и CANDY', tags: 'нрп haier candy наличие возврат справка сц', text:
      'Товары брендов HAIER и CANDY ОБЯЗАТЕЛЬНО должны быть в наличии при оформлении возврата от покупателя по справке СЦ о неремонтопригодности. Если в справке указано, что изделие осталось на хранении в АСЦ — такая запись не принимается к рассмотрению.' },
    { t: 'Акт проверки качества', tags: 'акт проверка качества недостатки экспертиза', text:
      'Акт по результатам проверки качества оформляется в разделе «Акт». Если заявленные недостатки отсутствуют — оснований для гарантийного ремонта, замены или возврата денег нет. При споре с покупателем действует п. 11 ст. 20 Закона РБ «О защите прав потребителей» №90-3 от 09.01.2002: продавец проводит экспертизу за свой счёт; если недостатки отсутствуют или возникли по вине покупателя — покупатель возмещает расходы на экспертизу и транспортировку. Покупатель вправе присутствовать при проверке и оспорить заключение в суде.' },
    { t: 'Лояльность и Защита+', tags: 'лояльность защита+ купон скидка', text:
      'Раздел «Лояльность» — программа лояльности. Купон на скидку по договору «Защита+» — см. инструкцию «Выдача купона на скидку на условии договора Защита+» в разделе «Инструкции», категория «Программы».' },
    { t: 'Документы в разделе «Инструкции»', tags: 'инструкции доставка упаковка расторжение кредит', text:
      'Категории инструкций: Логистика (рабочее место розницы по оформлению доставки, процесс ввода адреса, форма ввода адреса, упаковка товара), Программы (купон Защита+, лояльность, защита до 100р, сценарий компенсация/лизинг), Документооборот (расторжение кредитных сделок в 1С Торговля).' }
  ];
}

function readDynamicKB_() {
  const cache = CacheService.getScriptCache();
  const ck = 'ai:kb:dyn:v2';
  const cached = cache.get(ck);
  if (cached) { try { return JSON.parse(cached); } catch (e) {} }

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('ai_kb');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];

  const headers = data[0].map(function (h) { return String(h || '').trim().toLowerCase(); });
  const idx = {};
  headers.forEach(function (h, i) { idx[h] = i; });

  const out = [];
  const maxRows = Math.min(data.length - 1, 3000);
  for (let i = 1; i <= maxRows; i++) {
    const row = data[i];
    const active = row[idx['active']];
    if (!(active === true || String(active).toLowerCase() === 'true' || active === 1)) continue;
    const title = String(row[idx['title']] || '').trim();
    const text = String(row[idx['text']] || '').trim();
    if (!text) continue;
    out.push({
      t: title || String(row[idx['category']] || ''),
      tags: String(row[idx['tags']] || ''),
      text: text,
      section: String(row[idx['section']] || row[idx['category']] || '')
    });
  }
  try {
    const json = JSON.stringify(out);
    if (json.length < 95000) cache.put(ck, json, 300);
  } catch (e) {}
  return out;
}

function getAssistantKB_() {
  return getStaticKB_().concat(readDynamicKB_());
}

function buildSystemPrompt_(chunks) {
  var kb = chunks.map(function (c) {
    var s = '### ' + (c.t || '');
    if (c.section) s += ' [Документ: ' + c.section + ']';
    return s + '\n' + (c.text || '');
  }).join('\n\n');

  var kbBlock = chunks && chunks.length
    ? 'СПРАВОЧНАЯ БАЗА:\n' + kb
    : 'СПРАВОЧНАЯ БАЗА ПУСТА. Верни ровно строку [NO_ANSWER].';

  return 'Ты — помощник сотрудника портала ПАТИО. ' +
    'Отвечай только на русском, профессионально, точно и лаконично, без «воды». ' +
    'Учитывай историю диалога только для понимания вопроса, не как источник новых фактов. ' +
    'Если вопрос — продолжение предыдущего ответа, не переключай тему и не выдумывай отсутствующие фрагменты. ' +
    'Отвечай исключительно на основе СПРАВОЧНОЙ БАЗЫ ниже. Учитывай опечатки в названиях товаров, брендов и документов. ' +
    'Не выдумывай факты, номера документов, даты, суммы, статусы заказов и данные клиентов. ' +
    'Не называй персональные данные, программный код, токены и служебные URL. ' +
    'Если нужен список, давай все пункты, которые есть в переданных фрагментах. ' +
    'Если в базе есть только часть списка, честно укажи, что в выгрузке есть только эта часть, и не додумывай остальное. ' +
    'Если необходимых данных нет — верни ровно строку [NO_ANSWER]. ' +
    'Не используй Markdown или HTML-теги. Для списков пиши с новой строки с тире «— ». ' +
    'Структура ответа: 1) суть; ' +
    '2) при необходимости один короткий уточняющий вопрос в тегах [FOLLOWUP]...[/FOLLOWUP]; ' +
    '3) последней строкой «Ответ основан на: <документ из базы>», если ответ взят из документа.\n\n' +
    kbBlock;
}
function normalizeQuestion_(q) {
  return String(q || '').toLowerCase().replace(/ё/g, 'е')
    .replace(/[^а-яa-z0-9\s+]/g, ' ').replace(/\s+/g, ' ').trim();
}

function qWords_(norm) {
  return norm ? norm.split(' ').filter(function (w) { return w.length > 2; }) : [];
}

function faqHash_(norm) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, norm, Utilities.Charset.UTF_8);
  return raw.map(function (b) { return (b < 0 ? b + 256 : b).toString(16).padStart(2, '0'); }).join('').slice(0, 32);
}

function isNoAnswer_(text) {
  const s = String(text || '');
  if (/\[NO_ANSWER\]/i.test(s)) return true;
  return /нет ответа|уточните у администратора|в базе нет|у меня пока нет|такой информации/i.test(s);
}

function faqGet_(cache, norm) {
  if (norm.length < 8) return null;
  const h = faqHash_(norm);
  const hit = cache.get(FAQ_PREFIX + h);
  if (hit) {
    try {
      const obj = JSON.parse(hit);
      if (obj && obj.answer && !isNoAnswer_(obj.answer)) return obj;
    } catch (e) {}
  }
  try {
    const idx = JSON.parse(cache.get(FAQ_IDX_KEY) || '[]');
    if (!idx.length) return null;
    const words = qWords_(norm);
    const wset = new Set(words);
    let best = null, bestScore = 0;
    idx.forEach(function (en) {
      let inter = 0;
      en.w.forEach(function (w) { if (wset.has(w)) inter++; });
      const uni = new Set(en.w.concat(words)).size;
      const score = uni ? inter / uni : 0;
      if (score > bestScore) { bestScore = score; best = en; }
    });
    if (best && bestScore >= ASSISTANT_SIM_THRESHOLD) {
      const hit2 = cache.get(FAQ_PREFIX + best.k);
      if (hit2) {
        const obj2 = JSON.parse(hit2);
        if (obj2 && obj2.answer && !isNoAnswer_(obj2.answer)) return obj2;
      }
    }
  } catch (e) {}
  return null;
}

function faqPut_(cache, norm, answer, section) {
  if (norm.length < 8) return;
  if (isNoAnswer_(answer)) return;
  const h = faqHash_(norm);
  cache.put(FAQ_PREFIX + h, JSON.stringify({ answer: String(answer).slice(0, 4000), section: section || '' }), ASSISTANT_CACHE_TTL);
  try {
    const idx = JSON.parse(cache.get(FAQ_IDX_KEY) || '[]');
    if (!idx.some(function (en) { return en.k === h; })) {
      idx.push({ k: h, w: qWords_(norm).slice(0, 30) });
      while (idx.length > 150) idx.shift();
      cache.put(FAQ_IDX_KEY, JSON.stringify(idx), ASSISTANT_CACHE_TTL);
    }
  } catch (e) {}
}

function stemRu_(word) {
  let w = String(word || '').toLowerCase().replace(/ё/g, 'е');
  if (w.length < 4) return w;
  const endings = [
    'иями', 'ями', 'ами', 'ией', 'иям', 'ием', 'иях', 'ию', 'ия', 'ии', 'ие', 'ий',
    'ыми', 'ими', 'ого', 'его', 'ому', 'ему', 'ых', 'их', 'ая', 'яя', 'ое',
    'ее', 'ую', 'юю', 'ой', 'ей', 'ом', 'ем', 'ам', 'ям', 'ах', 'ях', 'ов', 'ев',
    'ы', 'и', 'а', 'я', 'о', 'е', 'у', 'ю', 'й', 'ь'
  ];
  for (let i = 0; i < endings.length; i++) {
    const e = endings[i];
    if (w.length - e.length < 3) continue;
    if (w.endsWith(e)) { w = w.slice(0, w.length - e.length); break; }
  }
  return w;
}

function selectKBChunks_(question, kb) {
  kb = kb || getAssistantKB_();
  const normQ = normalizeQuestion_(question);
  const words = qWords_(normQ);

  const qStems = {};
  words.forEach(function (w) { qStems[w] = stemRu_(w); });

  const scored = kb.map(function (item) {
    const title = String(item.t || '');
    const tags = String(item.tags || '');
    const text = String(item.text || '');
    const hay = (title + ' ' + tags + ' ' + text).toLowerCase().replace(/ё/g, 'е');

    const hayStems = {};
    hay.split(/[^а-яa-z0-9]+/).forEach(function (w) {
      if (w.length >= 3) hayStems[stemRu_(w)] = true;
    });
    const titleStems = {};
    title.toLowerCase().replace(/ё/g, 'е').split(/[^а-яa-z0-9]+/).forEach(function (w) {
      if (w.length >= 3) titleStems[stemRu_(w)] = true;
    });
    const tagsStems = {};
    tags.toLowerCase().replace(/ё/g, 'е').split(/[^а-яa-z0-9]+/).forEach(function (w) {
      if (w.length >= 3) tagsStems[stemRu_(w)] = true;
    });

    let score = 0;
    words.forEach(function (w) {
      if (w.length < 3) return;
      let weight = 1;
      if (/[0-9]/.test(w) && /[a-z]/.test(w) && w.length > 4) weight = 8;
      else if (w.length > 6) weight = 2;
      else if (w.length > 4) weight = 1.5;

      const st = qStems[w];
      let hit = false, tHit = false;
      if (st && hayStems[st]) hit = true;
      if (!hit && hay.indexOf(w) >= 0) hit = true;
      if (!hit && w.length > 6 && hay.indexOf(w.substring(0, w.length - 2)) >= 0) hit = true;
      if (st && (titleStems[st] || tagsStems[st])) tHit = true;
      if (!tHit && (title.toLowerCase().indexOf(w) >= 0 || tags.toLowerCase().indexOf(w) >= 0)) tHit = true;

      if (hit) score += weight;
      if (tHit) score += weight * 0.5;
    });

    for (let i = 0; i < words.length - 1; i++) {
      const phrase = words[i] + ' ' + words[i + 1];
      if (phrase.length > 6 && hay.indexOf(phrase) >= 0) score += 3;
    }
    return { item: item, score: score };
  }).sort(function (a, b) { return b.score - a.score; });

  if (!scored.length || scored[0].score === 0) return [];

  let top = scored.slice(0, KB_MAX_CHUNKS).filter(function (s) { return s.score > 0; });

  const articleWords = words.filter(function (w) { return /[0-9]/.test(w) && /[a-z]/.test(w) && w.length > 4; });
  if (articleWords.length) {
    kb.forEach(function (item) {
      const hay = (String(item.t || '') + ' ' + String(item.tags || '') + ' ' + String(item.text || '')).toLowerCase();
      if (articleWords.some(function (w) { return hay.indexOf(w) >= 0; })) {
        if (!top.some(function (s) { return s.item === item; })) top.push({ item: item, score: 100 });
      }
    });
    top.sort(function (a, b) { return b.score - a.score; });
    top = top.slice(0, KB_MAX_CHUNKS + 2);
  }
  return top.map(function (s) { return s.item; });
}

function cleanAssistantAnswer_(answer) {
  let s = String(answer || '');
  s = s.replace(/\*\*(.+?)\*\*/g, '$1');
  s = s.replace(/(^|\n)\s*[\*\-]\s+/g, '$1• ');
  s = s.replace(/(^|\n)\s*Ответ основан на:\s*[^\n]+/i, '');
  s = s.replace(/\[NO_ANSWER\]\s*/ig, '');
  return s.trim();
}

function scoreModelName_(name) {
  let s = 0;
  if (/flash-lite/i.test(name)) s += 50;
  else if (/flash/i.test(name)) s += 30;
  else if (/pro/i.test(name)) s += 10;
  const m = name.match(/gemini-(\d+)(?:\.(\d+))?/i);
  if (m) s += (Number(m[1]) * 10 + Number(m[2] || 0)) / 10;
  if (/preview|exp|experimental|thinking/i.test(name)) s -= 40;
  if (/embedding|aqa|imagen|veo|tts|audio|live|native-audio|learnlm/i.test(name)) s -= 1000;
  return s;
}

function fetchGeminiModels_(force) {
  const cache = CacheService.getScriptCache();
  const ck = 'gemini:models:v3';
  if (!force) {
    const c = cache.get(ck);
    if (c) { try { return JSON.parse(c); } catch (e) {} }
  }
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return [];
  try {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', {
      headers: { 'x-goog-api-key': key },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      Logger.log('ListModels HTTP ' + res.getResponseCode() + ': ' + String(res.getContentText()).slice(0, 500));
      return [];
    }
    const body = JSON.parse(res.getContentText());
    const list = (body.models || [])
      .filter(function (m) { return (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0; })
      .map(function (m) { return String(m.name || '').replace(/^models\//, ''); })
      .filter(function (n) { return n && scoreModelName_(n) > -500; });
    list.sort(function (a, b) { return scoreModelName_(b) - scoreModelName_(a); });
    try { cache.put(ck, JSON.stringify(list), 1800); } catch (e) {}
    Logger.log('ListModels available (' + list.length + '): ' + list.slice(0, 15).join(', '));
    return list;
  } catch (err) {
    Logger.log('ListModels exception: ' + err);
    return [];
  }
}
function callGeminiOnce_(model, history, sysPrompt) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return { error: 'Ключ API не настроен', retryable: false, kind: 'no_key' };

  const payload = {
    system_instruction: { parts: [{ text: sysPrompt }] },
    contents: history.map(function (m) {
      return { role: m.role === 'user' ? 'user' : 'model', parts: [{ text: String(m.text || '') }] };
    }),
       generationConfig: { temperature: 0.0, topP: 0.8, maxOutputTokens: 4096 }
  };

  let res;
  try {
    res = UrlFetchApp.fetch(
      'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent',
      {
        method: 'post',
        contentType: 'application/json',
        headers: { 'x-goog-api-key': key },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      }
    );
  } catch (err) {
    const msg = (err && err.message) ? err.message : String(err);
    Logger.log('Gemini network error [' + model + ']: ' + msg);
    return { error: 'Сеть недоступна', retryable: true, status: 0, kind: 'network', raw: msg };
  }

  const code = res.getResponseCode();
  let body = null;
  try { body = JSON.parse(res.getContentText()); }
  catch (e) {
    Logger.log('Gemini non-JSON [' + model + '] HTTP ' + code + ': ' + String(res.getContentText()).slice(0, 500));
    return { error: 'Некорректный ответ API', retryable: code >= 500, status: code, kind: code >= 500 ? 'overload' : 'other' };
  }

  if (code === 200) {
    const cand = body.candidates && body.candidates[0];
    const text = cand && cand.content && cand.content.parts
      ? cand.content.parts.map(function (p) { return p.text || ''; }).join('')
      : '';
    if (!text) {
      Logger.log('Gemini empty text [' + model + ']: ' + JSON.stringify(body).slice(0, 500));
      return { error: 'Модель не вернула ответ', retryable: true, status: code, kind: 'overload' };
    }
    return { text: text, model: model };
  }

  const apiErr = (body && body.error && body.error.message) || ('HTTP ' + code);
  Logger.log('Gemini API error [' + model + '] HTTP ' + code + ': ' + apiErr);

  let kind = 'other';
  if (code === 429 || code === 503 || code === 500 || code === 502 || code === 504) kind = 'overload';
  else if (code === 404 || /no longer available|not found|not supported/i.test(apiErr)) kind = 'not_found';
  else if (code === 401 || code === 403) kind = 'auth';
  else if (code === 400) kind = 'bad_request';

  const retryable = (kind === 'overload' || kind === 'network');
  return { error: apiErr, raw: apiErr, retryable: retryable, status: code, kind: kind };
}

function callGemini_(history, sysPrompt) {
  const cache = CacheService.getScriptCache();
  const tried = {};
  let sawOverload = false, sawNotFound = false, sawAuth = false, lastErr = '';

  function tryOne(model) {
    if (!model || tried[model]) return null;
    tried[model] = true;
    if (cache.get('ai:cd:' + model)) {
      Logger.log('Gemini skip cooldown [' + model + ']');
      sawOverload = true;
      return null;
    }
    for (let attempt = 0; attempt < ASSISTANT_MAX_ATTEMPTS_PER_MODEL; attempt++) {
      const r = callGeminiOnce_(model, history, sysPrompt);
      if (r.text) return r;
      lastErr = r.error || lastErr;
      if (r.kind === 'overload') {
        sawOverload = true;
        try { cache.put('ai:cd:' + model, '1', ASSISTANT_MODEL_COOLDOWN_SEC); } catch (e) {}
      }
      if (r.kind === 'not_found') sawNotFound = true;
      if (r.kind === 'auth') sawAuth = true;
      if (!r.retryable) return r;
      if (attempt + 1 < ASSISTANT_MAX_ATTEMPTS_PER_MODEL) Utilities.sleep(900);
    }
    return null;
  }

  const dynamic = fetchGeminiModels_(false);
  const candidates = [];
  [ASSISTANT_MODEL].concat(ASSISTANT_MODEL_FALLBACKS || []).concat(dynamic).forEach(function (m) {
    if (m && candidates.indexOf(m) < 0) candidates.push(m);
  });

  const MAX_CANDIDATES = 3;
  const limitedCandidates = candidates.slice(0, MAX_CANDIDATES);

  for (let i = 0; i < limitedCandidates.length; i++) {
    const model = limitedCandidates[i];
    const r = tryOne(model);
    if (r && r.text) return r;
    if (r && r.kind === 'not_found' && r.error) {
      const m = String(r.error).match(/use\s+(?:the\s+)?models\/([a-zA-Z0-9._-]+)/i);
      if (m && m[1] && !tried[m[1]]) {
        Logger.log('Gemini hint model from 404: ' + m[1]);
        const r2 = tryOne(m[1]);
        if (r2 && r2.text) return r2;
      }
    }
    if (r && r.kind === 'auth') break;
  }

  if (sawNotFound) {
    const fresh = fetchGeminiModels_(true);
    for (let i = 0; i < Math.min(fresh.length, MAX_CANDIDATES); i++) {
      const r = tryOne(fresh[i]);
      if (r && r.text) return r;
      if (r && r.kind === 'auth') break;
    }
  }

  let friendly;
  if (sawOverload) friendly = 'Помощник временно перегружен, попробуйте через минуту.';
  else if (sawAuth) friendly = 'Ошибка ключа API ИИ. Сообщите администратору.';
  else if (sawNotFound) friendly = 'Модель ИИ устарела или недоступна. Сообщите администратору.';
  else friendly = 'Не удалось получить ответ от ИИ. Попробуйте позже.';

  Logger.log('callGemini_ final: ' + friendly + ' | lastErr=' + lastErr);
  return { error: friendly };
}

function getLiveSources_() {
  const cache = CacheService.getScriptCache();
  const ck = 'ai:live:src:v1';
  const c = cache.get(ck);
  if (c) { try { return JSON.parse(c); } catch (e) {} }
  const out = [];
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SECTIONS_SHEET);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const url = String(data[i][2] || '').trim();
      const title = String(data[i][1] || '').trim();
      if (url.indexOf('https://script.google.com/macros/s/') !== 0) continue;
      out.push({ title: title, url: url });
    }
  } catch (e) {}
  try { cache.put(ck, JSON.stringify(out), 600); } catch (e) {}
  return out;
}

function getLiveText_(url) {
  const cache = CacheService.getScriptCache();
  const ck = 'ai:live:' + faqHash_(url);
  const c = cache.get(ck);
  if (c) return c;
  let html;
  try {
    const res = UrlFetchApp.fetch(url + (url.indexOf('?') < 0 ? '?' : '&') + 'kbexport=' + portalRedesignProperty_('KB_EXPORT_SECRET'), { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) return '';
    html = res.getContentText();
    if (/accounts\.google\.com|ServiceLogin/i.test(html)) return '';
  } catch (e) { return ''; }
  const text = htmlToText_(html).slice(0, 25000);
  if (text.length > 50) { try { cache.put(ck, text, 1800); } catch (e) {} }
  return text;
}

function liveChunksForQuestion_(question) {
  const sources = getLiveSources_();
  if (!sources.length) return [];
  const norm = normalizeQuestion_(question);
  const words = qWords_(norm);

  function stemOf(w) {
    if (w.length > 6) return w.substring(0, w.length - 2);
    if (w.length > 4) return w.substring(0, w.length - 1);
    return w;
  }

  const chosen = sources.filter(function (s) {
    return qWords_(normalizeQuestion_(s.title)).some(function (w) {
      const stem = stemOf(w);
      return stem.length > 4 && norm.indexOf(stem) >= 0;
    });
  });

  const hasArticle = words.some(function (w) { return /[0-9]/.test(w) && /[a-z]/.test(w) && w.length > 4; });
  if (!chosen.length && hasArticle) {
    sources.slice(0, 2).forEach(function (s) { chosen.push(s); });
  }
  if (!chosen.length) return [];

  const items = [];
  chosen.slice(0, 2).forEach(function (s) {
    const text = getLiveText_(s.url);
    if (!text) return;
    splitIntoChunks_(text, 1200).forEach(function (chunk, idx) {
      items.push({ t: s.title + ' — данные раздела', tags: s.title, text: chunk, section: s.title });
    });
  });
  if (!items.length) return [];
  return selectKBChunks_(question, items).slice(0, 4);
}

function splitFollowup_(answer) {
  const raw = String(answer || '');
  const tagMatch = raw.match(/\[FOLLOWUP\]([\s\S]*?)\[\/FOLLOWUP\]/i);
  if (tagMatch) {
    const follow = tagMatch[1].trim();
    const main = raw.replace(/\[FOLLOWUP\][\s\S]*?\[\/FOLLOWUP\]/ig, '').trim();
    return { main: main, follow: follow };
  }
  const lines = raw.split('\n');
  while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
  if (lines.length >= 2) {
    const last = lines[lines.length - 1].trim();
    if (last.length > 5 && last.length < 200 && last.charAt(last.length - 1) === '?') {
      return { main: lines.slice(0, -1).join('\n').trim(), follow: last };
    }
  }
  return { main: lines.join('\n').trim(), follow: '' };
}

function isMetaQuestion_(q) {
  var n = normalizeQuestion_(q);
  if (!n) return false;
  if (/что ты (можешь|умеешь|знаешь)|чем ты (можешь помочь|полезен)|твои (возможности|знания|умения)|кто ты|какие у тебя возможности/.test(n)) return true;
  if (/^(привет|здравствуйте|добрый день|добрый вечер|пока|спасибо|помощь|помоги|помочь|меню|что здесь можно сделать)(\s|$)/.test(n)) return true;
  return false;
}

function metaAnswer_() {
  const lines = [
    'Я помогаю сотруднику по базе знаний портала. Могу подсказать по разделам и документам.',
    'Разделы портала:',
    '— Контроль (Dashboard) — ошибки и сроки по магазинам;',
    '— Акт — акт проверки качества;',
    '— НРП — образцы актов неремонтопригодности по брендам;',
    '— Инструкции — логистика, программы, документооборот;',
    '— ТО — срок техобслуживания по «Защита+»;',
    '— 911 — установка и подключение техники;',
    '— Лояльность — купоны и скидки.'
  ];

  const docs = [];
  const seen = new Set();

  try {
    const kb = readDynamicKB_();
    kb.forEach(function (item) {
      let title = String(item.section || item.t || '').trim();
      title = title.replace(/\s*\(\d+\)$/, '').trim();
      if (!title || title === 'Код проекта' || seen.has(title)) return;
      seen.add(title);
      docs.push(title);
    });
  } catch (e) {}

  if (docs.length) {
    lines.push('Документы в базе знаний (например):');
    docs.slice(0, 8).forEach(function (title) {
      lines.push('— ' + title);
    });
    if (docs.length > 8) {
      lines.push('— и другие документы (' + (docs.length - 8) + ')');
    }
  }

  lines.push('Спросите о любом разделе, документе или вопросе.');
  return lines.join('\n');
}

function askAssistant(token, question, history) {
  const s = validateToken_(token);
  if (!s) return { ok: false, error: 'Сессия истекла, войдите заново' };
  if (!requireAdmin_(token)) return { ok: false, error: 'Раздел временно доступен только администраторам' };

  question = String(question || '').trim().slice(0, 1000);
  if (!question) return { ok: false, error: 'Введите вопрос' };

  const cache = CacheService.getScriptCache();
  const norm = normalizeQuestion_(question);

    if (isMetaQuestion_(question)) {
    var metaNorm = normalizeQuestion_(question);

    if (/^(привет|здравствуйте|добрый день|добрый вечер)(\s|$)/.test(metaNorm)) {
      return {
        ok: true,
        answer: 'Здравствуйте. Я помощник по документам портала ПАТИО. Напишите вопрос по нужному документу или теме.',
        followup: 'О каком документе вопрос?',
        section: '',
        grounded: false,
        noAnswer: false
      };
    }

    return { ok: true, answer: metaAnswer_(), followup: 'Что вы ищете?', section: 'Навигация по порталу', grounded: true, noAnswer: false };
  }

  history = (Array.isArray(history) ? history : [])
    .filter(function (m) {
      return m && (m.role === 'user' || m.role === 'model') && m.text;
    })
    .slice(-8)
    .map(function (m) {
      return { role: m.role, text: String(m.text).slice(0, 2000) };
    });

  let previousUserText = '';
  for (let i = history.length - 1; i >= 0; i--) {
    if (history[i].role === 'user' && history[i].text && !isMetaQuestion_(history[i].text)) {
      previousUserText = history[i].text;
      break;
    }
  }

  const contextKey = previousUserText
    ? normalizeQuestion_(previousUserText) + ' ' + norm
    : norm;

  const cached = faqGet_(cache, contextKey);
  if (cached) {
    try {
      const ss = SpreadsheetApp.getActive();
      const log = ss.getSheetByName('ai_log');
      if (log) log.appendRow([new Date(), s.login, s.shop || '', true, 'кэш с контекстом', question]);
    } catch (err) {}

    const spC = splitFollowup_(cached.answer);
    return {
      ok: true,
      answer: spC.main,
      followup: spC.follow,
      section: cached.section,
      fromCache: true,
      grounded: !!cached.section,
      noAnswer: false
    };
  }

  const globalKey = 'ai:global_rpm';
  const globalUsed = Number(cache.get(globalKey) || 0);
  if (globalUsed >= ASSISTANT_GLOBAL_RPM_LIMIT) {
    return { ok: false, error: 'Помощник немного занят, попробуйте через минуту' };
  }
  cache.put(globalKey, String(globalUsed + 1), 60);

  const rlKey = 'ailim:' + String(s.login).toLowerCase();
  const used = Number(cache.get(rlKey) || 0);
  if (used >= ASSISTANT_HOURLY_LIMIT) {
    return { ok: false, error: 'Лимит вопросов исчерпан (' + ASSISTANT_HOURLY_LIMIT + ' в час). Попробуйте позже.' };
  }

  var retrievalQuestion = question;
  if (previousUserText && question.length < 60) {
    retrievalQuestion = previousUserText + ' ' + question;
  }

    if (qWords_(norm).length <= 2 && /(^|\s)то(\s|$)/.test(norm)) {
    retrievalQuestion += ' техническое обслуживание';
  }

  const kb = getAssistantKB_();
  const chunks = selectKBChunks_(retrievalQuestion, kb)
    .concat(liveChunksForQuestion_(retrievalQuestion));

  if (!chunks.length) {
    return {
      ok: true,
      answer: 'Такой информации у меня пока нет. Уточните, пожалуйста, у руководителя.',
      followup: '',
      section: '',
      grounded: false,
      noAnswer: true
    };
  }

  const sys = buildSystemPrompt_(chunks);
  const r = callGemini_(
    history.concat([{ role: 'user', text: question }]),
    sys
  );

  const noAnswer = r.text ? isNoAnswer_(r.text) : false;

  try {
    const ss = SpreadsheetApp.getActive();
    let log = ss.getSheetByName('ai_log');
    if (!log) {
      log = ss.insertSheet('ai_log');
      log.appendRow(['timestamp', 'login', 'shop', 'ok', 'error', 'question']);
    }
    log.appendRow([
      new Date(),
      s.login,
      s.shop || '',
      r.text ? true : false,
      r.error || (noAnswer ? 'без ответа' : ''),
      question
    ]);
  } catch (err) {}

  if (r.error) return { ok: false, error: r.error };

  cache.put(rlKey, String(used + 1), 3600);

  let answer = String(r.text || '');
  const sectionMatch = answer.match(/Ответ основан на:\s*([^\n]+)/i)
    || answer.match(/Источник:\s*([^\n]+)/i);
  const section = sectionMatch ? sectionMatch[1].trim() : '';
  answer = cleanAssistantAnswer_(answer);

  if (noAnswer) {
    answer = 'Такой информации у меня пока нет. Уточните, пожалуйста, у руководителя.';
  }

  let grounded = !!section;
  if (!noAnswer && !section && answer.length > 120 && /\d/.test(answer)) {
    grounded = false;
    answer += '\n\n⚠️ Ответ не подтверждён ссылкой на базу знаний — сверьтесь с документом или уточните у руководителя.';
  }

  if (!noAnswer) faqPut_(cache, contextKey, answer, section);

  const sp = splitFollowup_(answer);
  return {
    ok: true,
    answer: sp.main,
    followup: sp.follow || (noAnswer ? '' : 'Могу подсказать что ещё?'),
    section: section,
    grounded: grounded,
    noAnswer: noAnswer
  };
}

function getAssistantStats(token) {
  if (!requireAdmin_(token)) return { ok: false, error: 'Нет доступа' };
  const sh = SpreadsheetApp.getActive().getSheetByName('ai_log');
  if (!sh || sh.getLastRow() < 2) return { ok: true, total: 0, today: 0, top: [] };
  const data = sh.getDataRange().getValues();
  const todayStart = new Date(); todayStart.setHours(0, 0, 0, 0);
  let today = 0;
  const perUser = {};
  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0] ? new Date(data[i][0]) : null;
    if (ts && ts >= todayStart) today++;
    const l = String(data[i][1] || '');
    if (l) perUser[l] = (perUser[l] || 0) + 1;
  }
  const top = Object.keys(perUser).map(function (k) { return { login: k, count: perUser[k] }; })
    .sort(function (a, b) { return b.count - a.count; }).slice(0, 10);
  return { ok: true, total: data.length - 1, today: today, top: top };
}

function testAssistant() {
  const r = callGemini_([{ role: 'user', text: 'Скажи «тест пройден»' }], buildSystemPrompt_(getStaticKB_()));
  Logger.log('РЕЗУЛЬТАТ: ' + JSON.stringify(r));
  return JSON.stringify(r);
}

function listGeminiModels() {
  return fetchGeminiModels_(true).join(', ');
}

function clearAssistantCache() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove('ai:kb:dyn:v2');
    cache.remove(FAQ_IDX_KEY);
    cache.remove('gemini:models:v3');
    cache.remove('ai:src:v1');
    for (let v = 1; v <= 20; v++) {
      try { cache.remove('aiqidx' + v); } catch (e) {} }
    return 'Кэш помощника очищен';
  } catch (e) { return 'Ошибка: ' + e; }
}
// ================ СБОР БАЗЫ ЗНАНИЙ ================

function getProjectSource_() {
  const cache = CacheService.getScriptCache();
  const ck = 'ai:src:v1';
  const c = cache.get(ck);
  if (c) { try { return JSON.parse(c); } catch (e) {} }

  const scriptId = ScriptApp.getScriptId();
  const token = ScriptApp.getOAuthToken();
  let res;
  try {
    res = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/' + scriptId + '/content', {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
  } catch (err) {
    Logger.log('getContent exception: ' + err);
    return [];
  }
  if (res.getResponseCode() !== 200) {
    Logger.log('getContent HTTP ' + res.getResponseCode() + ': ' + String(res.getContentText()).slice(0, 300));
    return [];
  }
  const body = JSON.parse(res.getContentText());
  const files = (body.files || [])
    .filter(function (f) { return f.type === 'SERVER_JS' && f.source; })
    .map(function (f) { return { name: f.name, source: f.source }; });
  try { cache.put(ck, JSON.stringify(files), 1800); } catch (e) {}
  return files;
}

function gsToKBRecords_(file) {
  const src = file.source;
  const comments = [];
  src.split('\n').forEach(function (l) {
    const t = l.trim();
    if ((t.indexOf('//') === 0 || t.indexOf('/*') === 0 || t.indexOf('*') === 0) && /[а-яё]/i.test(t)) {
      comments.push(t.replace(/^\/+\**\s*/, ''));
    }
  });
  const fnNames = (src.match(/function\s+([a-zA-Z0-9_]+)/g) || [])
    .map(function (s) { return s.replace('function ', ''); }).join(', ');
  const strings = extractStringsFromJs_(src);

  const text = ('Файл ' + file.name + '.gs. Функции: ' + fnNames +
    '\nСообщения и строки:\n' + strings +
    '\nКомментарии:\n' + comments.join('\n')).slice(0, 12000);

  return splitIntoChunks_(text, 1200).map(function (chunk, idx) {
    return {
      category: 'Код: ' + file.name,
      title: file.name + '.gs (код' + (chunk ? ', часть ' + (idx + 1) : '') + ')',
      tags: file.name + ' код функции ' + fnNames.substring(0, 200),
      text: chunk,
      section: 'Код проекта',
      source: 'gs:' + file.name
    };
  });
}

function htmlToText_(html) {
  if (!html) return '';
  html = html.replace(/<style[\s\S]*?<\/style>/gi, ' ');
  const scripts = html.match(/<script[\s\S]*?<\/script>/gi) || [];
  const scriptText = scripts.map(function (s) { return extractStringsFromJs_(s); }).join('\n');
  html = html.replace(/<script[\s\S]*?<\/script>/gi, ' ');
  html = html.replace(/<\/(p|div|li|tr|h[1-6]|section|article)>/gi, '\n');
  html = html.replace(/<br\s*\/?>/gi, '\n');
  html = html.replace(/<[^>]+>/g, ' ');
  html = html.replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'");
  html = html.replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
  return (html + '\n' + scriptText).trim().slice(0, 25000);
}

function extractStringsFromJs_(js) {
  const out = [];
  js = String(js || '');
  if (js.length > 200000) js = js.slice(0, 200000);

  function addStr(s) {
    if (!s) return;
    const t = String(s).replace(/\s+/g, ' ').trim();
    if (!t) return;
    if (/^[a-z0-9_\-\/\.:]+$/i.test(t) && !/[а-яё]/i.test(t)) return;
    if (/^(https?:)?\/\//i.test(t)) return;
    if (/^(.)\1+$/.test(t)) return;
    if (t.length < 15) return;
    out.push(t);
  }

  const re1 = /(['"])((?:\\.|[^\\\n]){15,500}?)\1/g;
  let m;
  while ((m = re1.exec(js)) !== null) addStr(m[2]);

  const re2 = /`([^`]{15,2000}?)`/g;
  while ((m = re2.exec(js)) !== null) addStr(m[1]);

  return out.join('\n');
}

function splitIntoChunks_(text, maxLen) {
  maxLen = maxLen || 1200;
  text = String(text || '');
  if (!text) return [];
  const out = [];
  let i = 0;
  while (i < text.length) {
    let end = Math.min(i + maxLen, text.length);
    if (end < text.length) {
      const cut = text.lastIndexOf('\n', end);
      if (cut > i + maxLen * 0.5) end = cut;
    }
    const chunk = text.substring(i, end).trim();
    if (chunk) out.push(chunk);
    i = end;
  }
  return out;
}

function sheetToKB_(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(function (h) { return String(h || '').trim(); });
  const out = [];
  const limit = Math.min(data.length - 1, 500);
  for (let i = 1; i <= limit; i++) {
    const row = data[i];
    const vals = row.map(function (v) { return String(v || '').trim(); });
    if (vals.every(function (v) { return !v; })) continue;
    const titleParts = vals.slice(0, 2).filter(Boolean);
    const title = titleParts.join(' — ') || (sheetName + ' строка ' + (i + 1));
    const textParts = [];
    for (let j = 0; j < vals.length; j++) {
      if (!vals[j]) continue;
      const h = headers[j] || ('Колонка ' + (j + 1));
      textParts.push(h + ': ' + vals[j]);
    }
    const text = textParts.join('\n').slice(0, 4000);
    const tags = headers.concat(vals.slice(0, 3)).join(' ');
    out.push({ title: title, tags: tags, text: text });
  }
  return out;
}

function refreshAssistantKnowledge() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('ai_kb');
  if (!sh) sh = ss.insertSheet('ai_kb');
  const headers = ['id','category','title','tags','text','section','active','source','updated'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  const oldLast = sh.getLastRow();
  if (oldLast > 1) sh.getRange(2, 1, oldLast - 1, headers.length).clearContent();

  const records = [];
  const now = new Date();

  const htmlFiles = ASSISTANT_HTML_FILES.slice();
  try {
    const secSh = ensureSectionsSheet_();
    const secData = secSh.getDataRange().getValues();
    for (let i = 1; i < secData.length; i++) {
      const f = String(secData[i][7] || '').trim();
      if (f && htmlFiles.indexOf(f) < 0) htmlFiles.push(f);
    }
  } catch (e) {}

  htmlFiles.forEach(function (file) {
    if (!file || file === 'Assistant' || file === 'Index') return;
    try {
      const raw = HtmlService.createTemplateFromFile(file).getRawContent();
      if (!raw) return;
      const text = htmlToText_(raw);
      if (!text || text.length < 20) return;
      const chunks = splitIntoChunks_(text, 1200);
      chunks.forEach(function (chunk, idx) {
        records.push({
          category: 'HTML: ' + file,
          title: file + (chunks.length > 1 ? ' (' + (idx + 1) + ')' : ''),
          tags: file + ' ' + chunk.substring(0, 100),
          text: chunk,
          section: file,
          source: 'html:' + file
        });
      });
    } catch (e) { Logger.log('HTML source skip ' + file + ': ' + e); }
  });

  try {
    const srcFiles = getProjectSource_();
    Logger.log('GS source files: ' + srcFiles.length);
    srcFiles.forEach(function (f) {
      try {
        gsToKBRecords_(f).forEach(function (r) { records.push(r); });
      } catch (e) { Logger.log('GS file skip ' + f.name + ': ' + e); }
    });
  } catch (e) { Logger.log('GS source skip: ' + e); }

  ss.getSheets().forEach(function (sheet) {
    const name = sheet.getName();
    if (ASSISTANT_SHEET_BLACKLIST.indexOf(name) >= 0) return;
    if (name.indexOf('users_backup_') === 0) return;
    try {
      const recs = sheetToKB_(name);
      recs.forEach(function (r) {
        records.push({
          category: name,
          title: r.title,
          tags: r.tags,
          text: r.text,
          section: name,
          source: 'sheet:' + name
        });
      });
    } catch (e) { Logger.log('Sheet source skip ' + name + ': ' + e); }
  });

  try {
    const secSh2 = ensureSectionsSheet_();
    const secData2 = secSh2.getDataRange().getValues();
    for (let j = 1; j < secData2.length; j++) {
      const url = String(secData2[j][2] || '').trim();
      const title = String(secData2[j][1] || '').trim();
      const mode = String(secData2[j][3] || '').trim().toLowerCase();
      if (!url || url.indexOf('__page=') === 0) continue;
      if (url.indexOf('https://script.google.com/macros/s/') !== 0) continue;
      if (mode !== 'link' && mode !== 'iframe') continue;
      try {
        const res = UrlFetchApp.fetch(url + (url.indexOf('?') < 0 ? '?' : '&') + 'kbexport=' + portalRedesignProperty_('KB_EXPORT_SECRET'), { muteHttpExceptions: true, followRedirects: true });
        if (res.getResponseCode() !== 200) continue;
        const html = res.getContentText();
        if (/accounts\.google\.com|ServiceLogin/i.test(html)) continue;
        const text2 = htmlToText_(html);
        if (!text2 || text2.length < 50) continue;
        const chunks2 = splitIntoChunks_(text2, 1200);
        chunks2.forEach(function (chunk, idx) {
          records.push({
            category: 'URL: ' + title,
            title: title + (chunks2.length > 1 ? ' (' + (idx + 1) + ')' : ''),
            tags: title + ' ' + chunk.substring(0, 100),
            text: chunk,
            section: title,
            source: 'url:' + url
          });
        });
      } catch (e) { Logger.log('URL source skip ' + url + ': ' + e); }
    }
  } catch (e) {}

  const maxRecords = 2500;
  let finalRecords = records;
  if (finalRecords.length > maxRecords) {
    Logger.log('Too many KB records (' + finalRecords.length + '), truncating to ' + maxRecords);
    finalRecords = finalRecords.slice(0, maxRecords);
  }

  const rows = finalRecords.map(function (r, i) {
    return [i + 1, r.category, r.title, r.tags, String(r.text).slice(0, 4000), r.section, true, r.source, now];
  });
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);

  try {
    const cache = CacheService.getScriptCache();
    cache.remove('ai:kb:dyn:v2');
    cache.remove(FAQ_IDX_KEY);
    cache.remove('ai:src:v1');
  } catch (e) {}

  return { ok: true, count: rows.length };
}

// ================== АВТООБУЧЕНИЕ ИЗ ПАПКИ DRIVE ==================
const KB_DOCS_FOLDER_NAME = 'AI база знаний';

function findKbFolder_() {
  const it = DriveApp.getFoldersByName(KB_DOCS_FOLDER_NAME);
  return it.hasNext() ? it.next() : null;
}

function deactivateKbRowsBySource_(sh, src) {
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][7] || '') === src) sh.getRange(i + 1, 7).setValue(false);
  }
}

function autoLearnFromDrive() {
  const folder = findKbFolder_();
  if (!folder) return { ok: false, error: 'Папка «' + KB_DOCS_FOLDER_NAME + '» не найдена на Drive' };

  const props = PropertiesService.getScriptProperties();
  let state = {};
  try { state = JSON.parse(props.getProperty('ai:kbdocs:state') || '{}'); } catch (e) {}

  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('ai_kb');
  if (!sh) { sh = ss.insertSheet('ai_kb'); sh.appendRow(['id','category','title','tags','text','section','active','source','updated']); }

  const newState = {};
  let added = 0, relearned = 0, skipped = 0, removed = 0;

  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const id = f.getId();
    const mod = f.getLastUpdated().toISOString();

    const mime = String(f.getMimeType() || '');
    let text = '';
    try {
      if (mime === 'text/plain' || /\.txt$/i.test(f.getName())) {
        text = f.getBlob().getDataAsString('UTF-8');
      } else if (mime === 'application/vnd.google-apps.document') {
        const resp = UrlFetchApp.fetch(
          'https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain',
          { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true }
        );
        if (resp.getResponseCode() === 200) {
          text = resp.getContentText('UTF-8');
        } else {
          Logger.log('Экспорт не удался (' + f.getName() + '): HTTP ' + resp.getResponseCode());
        }
      }
    } catch (e) {
      Logger.log('Ошибка чтения ' + f.getName() + ': ' + e);
    }

    text = String(text || '').trim();
    if (text.length < 30) {
      Logger.log('Пропуск «' + f.getName() + '» — тип: ' + mime + ', текст пустой или слишком короткий');
      skipped++;
      continue;
    }
    newState[id] = mod;
    if (state[id] === mod) { newState[id] = mod; skipped++; continue; }
    newState[id] = mod;
    if (state[id]) { deactivateKbRowsBySource_(sh, 'drive:' + id); relearned++; }

    const chunks = splitIntoChunks_(text, 1200);
    chunks.forEach(function (chunk, idx) {
      sh.appendRow([sh.getLastRow() + 1, 'Документ: ' + f.getName(), f.getName() + (chunks.length > 1 ? ' (' + (idx + 1) + ')' : ''), f.getName(), chunk.slice(0, 4000), f.getName(), true, 'drive:' + id, new Date()]);
    });
    added += chunks.length;
  }

  Object.keys(state).forEach(function (oldId) {
    if (!newState[oldId]) { deactivateKbRowsBySource_(sh, 'drive:' + oldId); removed++; }
  });

  props.setProperty('ai:kbdocs:state', JSON.stringify(newState));
  const purged = purgeInactiveKbRows_();
  clearAssistantCache();
  Logger.log('autoLearn: added=' + added + ' relearned=' + relearned + ' removed=' + removed + ' skipped=' + skipped + ' purged=' + purged);
  return { ok: true, added: added, relearned: relearned, removed: removed, skipped: skipped, purged: purged };
}

function purgeInactiveKbRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('ai_kb');
  if (!sh || sh.getLastRow() < 2) return 0;
  const data = sh.getDataRange().getValues();
  let removed = 0;
  for (let i = data.length - 1; i >= 1; i--) {
    const a = data[i][6];
    const isActive = a === true || String(a).trim().toLowerCase() === 'true';
    if (!isActive) { sh.deleteRow(i + 1); removed++; }
  }
  return removed;
}

function runInstallKbTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoLearnFromDrive') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('autoLearnFromDrive').timeBased().everyHours(6).create();
  return 'Триггер установлен: автообучение каждые 6 часов';
}
function debugAssistantKB() {
  var result = debugAssistantKB_();
  Logger.log(JSON.stringify(result));
  return {
    total: result.total,
    rowFound: result.rowFound,
    rowTextLength: result.rowTextLength,
    rowHasVacuum: result.rowHasVacuum,
    rowHasWorkTerms: result.rowHasWorkTerms,
    selectedCount: result.selectedCount
  };
}
// --- КОНЕЦ ФАЙЛА. Все 9 частей вставлены. ---