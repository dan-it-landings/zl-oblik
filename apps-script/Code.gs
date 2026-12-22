/**
 * Облік учасників ГО «Звичайні люди» — API для кабінету ведучого.
 * Інтерфейс: https://dan-it-landings.github.io/zl-oblik/ (GitHub Pages), цей скрипт лише читає і пише таблицю.
 * Аркуші: Учасники, Відвідування, Заходи, Ведучі, Довідники, Звіт.
 * Ведучі: аркуш «Ведучі» — Email | Ім'я | PIN | Активний (Так/Ні) | Роль (адміністратор — порожньо для ведучого).
 */
var PUBLIC_URL = 'https://dan-it-landings.github.io/zl-oblik/';
var TOKEN_DAYS = 30;      // «Запам'ятати мене»
var SHORT_HOURS = 12;     // вхід без «Запам'ятати мене»

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sh_(n) { return ss_().getSheetByName(n); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function norm_(s) { return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim(); }
function digits_(s) { return String(s == null ? '' : s).replace(/\D/g, ''); }
function qrUrl_(id) { return PUBLIC_URL + '?p=c&id=' + id; }
function txt_(v) { return String(v == null ? '' : v).trim(); }

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.a) return out_(api_(p));
  return HtmlService.createHtmlOutput('<meta http-equiv="refresh" content="0;url=' + PUBLIC_URL + '">');
}
function doPost(e) {
  var b = {};
  try { b = JSON.parse(e.postData.contents); } catch (x) {}
  return out_(api_(b));
}
function api_(b) {
  try {
    var f = API[b.a];
    if (!f) return { ok: false, error: 'Невідома дія' };
    return { ok: true, data: f(b) };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

// ---------- Вхід ----------
function host_(b) {
  var t = txt_(b.token), props = PropertiesService.getScriptProperties();
  var v = t && props.getProperty('tok_' + t);
  if (!v) throw new Error('AUTH');
  var o = JSON.parse(v), now = Date.now();
  if (o.exp < now) { props.deleteProperty('tok_' + t); throw new Error('AUTH'); }
  // «Запам'ятати мене»: поки телефоном користуються, вхід продовжується ще на 30 днів (не частіше разу на добу)
  if (o.remember && o.exp - now < (TOKEN_DAYS - 1) * 864e5) { o.exp = now + TOKEN_DAYS * 864e5; props.setProperty('tok_' + t, JSON.stringify(o)); }
  return o;
}
// Роль читається з аркуша щоразу, тож зміна ролі діє одразу, без повторного входу
function isAdmin_(email) {
  var rows = sh_('Ведучі').getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (norm_(rows[i][0]) === norm_(email)) return norm_(rows[i][3]) !== 'ні' && norm_(rows[i][4]).indexOf('адмін') === 0;
  }
  return false;
}
function login_(b) {
  var email = norm_(b.email), pin = txt_(b.pin);
  if (!email || !pin) throw new Error('Введіть пошту і PIN');
  var cache = CacheService.getScriptCache(), key = 'fail_' + email, fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Забагато спроб. Спробуйте через 10 хвилин');
  var rows = sh_('Ведучі').getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (norm_(rows[i][0]) === email && txt_(rows[i][2]) === pin && norm_(rows[i][3]) !== 'ні') {
      var props = PropertiesService.getScriptProperties();
      var all = props.getProperties(), now = Date.now();
      Object.keys(all).forEach(function (k) {
        if (k.indexOf('tok_') === 0) { try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (x) { props.deleteProperty(k); } }
      });
      var token = Utilities.getUuid(), remember = !!b.remember;
      var o = { email: email, name: txt_(rows[i][1]) || email, remember: remember, exp: now + (remember ? TOKEN_DAYS * 864e5 : SHORT_HOURS * 36e5) };
      props.setProperty('tok_' + token, JSON.stringify(o));
      cache.remove(key);
      return { token: token, name: o.name, email: email, remember: remember, isAdmin: norm_(rows[i][4]).indexOf('адмін') === 0 };
    }
  }
  cache.put(key, String(fails + 1), 600);
  throw new Error('Невірна пошта або PIN');
}

// ---------- Довідники ----------
function config_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('cfg3');
  if (hit) return JSON.parse(hit);
  var sh = sh_('Довідники'), last = Math.max(sh.getLastRow(), 2);
  var v = sh.getRange(2, 1, last - 1, 6).getValues();
  function col(i) { return v.map(function (r) { return txt_(r[i]); }).filter(String); }
  var types = {}, seen = {};
  function add(p, e) { if (!p || !e || seen[p + '|' + e]) return; seen[p + '|' + e] = 1; (types[p] = types[p] || []).push(e); }
  v.forEach(function (r) { add(txt_(r[4]), txt_(r[5])); });
  var ev = sh_('Заходи'), n = ev.getLastRow();
  if (n > 1) ev.getRange(2, 3, n - 1, 3).getValues().reverse().forEach(function (r) { add(txt_(r[0]), txt_(r[2])); });
  var c = { projects: col(0), locations: col(1), ageGroups: col(2), eventTypes: types };
  cache.put('cfg3', JSON.stringify(c), 300);
  return c;
}

// ---------- Заходи ----------
var EV_COLS = ['id', 'date', 'project', 'location', 'event', 'topic', 'goal', 'description', 'summary', 'change', 'host', 'hostEmail', 'created', 'updated'];
function evObj_(r) {
  var o = {};
  EV_COLS.forEach(function (k, i) {
    var v = r[i];
    if (v instanceof Date) v = Utilities.formatDate(v, 'Europe/Kyiv', k === 'date' ? 'yyyy-MM-dd' : 'dd.MM.yyyy HH:mm');
    o[k] = txt_(v);
  });
  return o;
}
function evRow_(id) {
  var sh = sh_('Заходи');
  var c = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  return c ? c.getRow() : 0;
}
function eventCounts_() {
  var at = sh_('Відвідування'), n = at.getLastRow(), m = {};
  if (n > 1) at.getRange(2, 9, n - 1, 1).getValues().forEach(function (r) { var k = txt_(r[0]); if (k) m[k] = (m[k] || 0) + 1; });
  return m;
}
function eventsList_(b) {
  host_(b);
  var sh = sh_('Заходи'), n = sh.getLastRow();
  if (n < 2) return [];
  var cnt = eventCounts_(), since = txt_(b.since);
  var list = sh.getRange(2, 1, n - 1, 14).getValues().filter(function (r) { return txt_(r[0]); }).map(function (r) {
    var o = evObj_(r); o.count = cnt[o.id] || 0; delete o.description; delete o.goal; delete o.change; return o;
  }).filter(function (o) { return !since || o.date >= since; });
  list.sort(function (a, c) { return a.date === c.date ? (a.id < c.id ? 1 : -1) : (a.date < c.date ? 1 : -1); });
  return list.slice(0, 500);
}
function eventGet_(b) {
  var h = host_(b);
  var row = evRow_(txt_(b.id));
  if (!row) throw new Error('Захід не знайдено');
  var o = evObj_(sh_('Заходи').getRange(row, 1, 1, 14).getValues()[0]);
  var admin = isAdmin_(h.email), author = norm_(o.hostEmail) === h.email;
  o.canEdit = author;
  o.isAdmin = admin;
  o.canUncheck = admin || author;
  var at = sh_('Відвідування'), hits = at.getRange('I:I').createTextFinder(o.id).matchEntireCell(true).findAll();
  o.attendees = hits.map(function (h) {
    var r = at.getRange(h.getRow(), 1, 1, 3).getValues()[0];
    return { id: txt_(r[1]), name: txt_(r[2]), time: r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Kyiv', 'HH:mm') : txt_(r[0]) };
  });
  o.canDelete = (admin || author) && o.attendees.length === 0;
  return o;
}
function eventSave_(b) {
  var h = host_(b), e = b.event || {};
  ['project', 'location', 'event', 'date'].forEach(function (k) { if (!txt_(e[k])) throw new Error('Заповніть проєкт, локацію, захід і дату'); });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(txt_(e.date))) throw new Error('Невірна дата');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sh_('Заходи'), now = new Date(), id = txt_(e.id), row = id ? evRow_(id) : 0;
    var vals = ["'" + txt_(e.date), txt_(e.project), txt_(e.location), txt_(e.event), txt_(e.topic), txt_(e.goal), txt_(e.description), txt_(e.summary), txt_(e.change)];
    if (id && !row) throw new Error('Захід не знайдено');
    if (row) {
      if (norm_(sh.getRange(row, 12).getValue()) !== h.email) throw new Error('Редагувати захід може лише його автор');
      sh.getRange(row, 2, 1, 9).setValues([vals]);
      sh.getRange(row, 14).setValue(now);
    } else {
      var n = sh.getLastRow(), max = 0;
      if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) { var k = parseInt(digits_(r[0]), 10); if (k > max) max = k; });
      id = 'EV-' + ('0000' + (max + 1)).slice(-4);
      sh.appendRow([id].concat(vals, [h.name, h.email, now, now]));
    }
    CacheService.getScriptCache().remove('cfg3');
    return { id: id };
  } finally { lock.releaseLock(); }
}
// Видалити можна лише захід без відміток — автор або адміністратор
function eventDelete_(b) {
  var h = host_(b), id = txt_(b.id);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sh_('Заходи'), row = evRow_(id);
    if (!row) throw new Error('Захід не знайдено');
    if (norm_(sh.getRange(row, 12).getValue()) !== h.email && !isAdmin_(h.email)) throw new Error('Видалити захід може його автор або адміністратор');
    if (sh_('Відвідування').getRange('I:I').createTextFinder(id).matchEntireCell(true).findNext()) throw new Error('На заході вже є відмітки. Спершу приберіть їх або залиште захід');
    sh.deleteRow(row);
    CacheService.getScriptCache().remove('cfg3');
    return { id: id };
  } finally { lock.releaseLock(); }
}

// ---------- Учасники ----------
function normPhone_(p) {
  var d = digits_(p);
  if (d.length === 10 && d.charAt(0) === '0') d = '38' + d;
  if (d.length === 9) d = '380' + d;
  return (d.length === 12 && d.indexOf('380') === 0) ? '+' + d : '';
}
function bd_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Europe/Kyiv', 'yyyy-MM-dd') : txt_(v); }
function ageOf_(iso) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); if (!m) return null;
  var y = +m[1], mo = +m[2], d = +m[3], now = new Date();
  var t = Utilities.formatDate(now, 'Europe/Kyiv', 'yyyy-MM-dd').split('-').map(Number);
  if (y < 1910 || iso > t.join('-').replace(/-(\d)(?=-|$)/g, '-0$1')) return null;
  var a = t[0] - y; if (t[1] < mo || (t[1] === mo && t[2] < d)) a--;
  return a < 0 ? null : a;
}
function ageGroupFor_(age) {
  var re = age < 14 ? /^Дитина/ : age < 18 ? /^Підліток/ : age < 60 ? /^Дорослий 18/ : /60/;
  var g = config_().ageGroups.filter(function (x) { return re.test(x); });
  return g[0] || '';
}
function pObj_(r) {
  return { id: txt_(r[0]), name: txt_(r[2]), phone: txt_(r[3]), project: txt_(r[4]), location: txt_(r[5]), ageGroup: txt_(r[6]), guardian: txt_(r[7]), birthDate: bd_(r[10]), url: qrUrl_(txt_(r[0])) };
}
function search_(b) {
  host_(b);
  var q = norm_(b.q), qd = digits_(b.q);
  if (q.length < 2) return [];
  var data = sh_('Учасники').getDataRange().getValues(), res = [];
  for (var i = data.length - 1; i >= 1 && res.length < 30; i--) {
    var hit = norm_(data[i][2]).indexOf(q) >= 0 || (qd.length >= 4 && digits_(data[i][3]).indexOf(qd) >= 0) || norm_(data[i][0]) === q;
    if (hit) res.push(pObj_(data[i]));
  }
  return res;
}
function personGet_(b) {
  host_(b);
  var id = txt_(b.id).toUpperCase(), ps = sh_('Учасники');
  var c = ps.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  if (!c) throw new Error('Учасника не знайдено');
  var o = pObj_(ps.getRange(c.getRow(), 1, 1, 11).getValues()[0]);
  var at = sh_('Відвідування');
  o.visits = at.getRange('B:B').createTextFinder(id).matchEntireCell(true).findAll().map(function (h) {
    var r = at.getRange(h.getRow(), 1, 1, 9).getValues()[0];
    return { date: txt_(r[6]), event: txt_(r[5]), location: txt_(r[4]), eventId: txt_(r[8]) };
  }).reverse();
  return o;
}
function register_(b) {
  var h = null;
  if (b.token) h = host_(b);
  if (!txt_(b.name) || !txt_(b.phone) || !txt_(b.project) || !txt_(b.location) || !txt_(b.birthDate)) throw new Error('Заповніть обовʼязкові поля');
  var bd = txt_(b.birthDate), age = ageOf_(bd);
  if (age === null) throw new Error('Перевірте дату народження');
  b.ageGroup = ageGroupFor_(age) || txt_(b.ageGroup);
  if (!b.ageGroup) throw new Error('Не вдалося визначити вікову групу');
  if (!b.consent) throw new Error('Потрібна згода на обробку персональних даних');
  if ((b.ageGroup.indexOf('Дитина') === 0 || b.ageGroup.indexOf('Підліток') === 0) && !txt_(b.guardian)) throw new Error('Для дитини або підлітка вкажіть ПІБ батьків чи опікуна');
  var phone = normPhone_(b.phone);
  if (!phone) throw new Error('Перевірте номер телефону: потрібно +380 і 9 цифр (наприклад, +380671234567)');
  var name = txt_(b.name).replace(/\s+/g, ' '), res;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sh_('Учасники'), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (normPhone_(data[i][3]) === phone && norm_(data[i][2]) === norm_(name)) { res = { id: data[i][0], name: data[i][2], existing: true }; break; }
    }
    if (!res) {
      var max = 0;
      for (var m = 1; m < data.length; m++) { var k = parseInt(digits_(data[m][0]), 10); if (k > max) max = k; }
      var id = 'ZL-' + ('0000' + (max + 1)).slice(-4);
      sh.appendRow([id, new Date(), name, "'" + phone, b.project, b.location, b.ageGroup, txt_(b.guardian), 'Так', h ? 'ведучий: ' + h.name : 'самостійно', "'" + bd]);
      res = { id: id, name: name, existing: false };
    }
  } finally { lock.releaseLock(); }
  res.url = qrUrl_(res.id);
  if (h && txt_(b.eventId)) res.checkin = checkin_({ token: b.token, id: res.id, eventId: b.eventId });
  return res;
}
function findMyCode_(b) {
  var ph = digits_(b.phone).slice(-9), sn = norm_(b.surname);
  if (ph.length < 9 || sn.length < 2) throw new Error('Вкажіть телефон і прізвище');
  var data = sh_('Учасники').getDataRange().getValues(), res = [];
  for (var i = 1; i < data.length; i++) {
    if (digits_(data[i][3]).slice(-9) === ph && norm_(data[i][2]).indexOf(sn) === 0) res.push({ id: data[i][0], name: data[i][2], url: qrUrl_(data[i][0]) });
  }
  return res;
}

// ---------- Відмітка ----------
function checkin_(b) {
  var h = host_(b);
  var id = txt_(b.id).toUpperCase(), evId = txt_(b.eventId);
  if (!/^ZL-\d+$/.test(id)) return { status: 'not_found', id: id };
  var ps = sh_('Учасники');
  var c = ps.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  if (!c) return { status: 'not_found', id: id };
  var p = ps.getRange(c.getRow(), 1, 1, 7).getValues()[0];
  var er = evRow_(evId);
  if (!er) throw new Error('Поточний захід не знайдено. Оберіть захід у кабінеті');
  var ev = evObj_(sh_('Заходи').getRange(er, 1, 1, 14).getValues()[0]);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var at = sh_('Відвідування');
    var hits = at.getRange('B:B').createTextFinder(id).matchEntireCell(true).findAll();
    for (var j = 0; j < hits.length; j++) {
      if (txt_(at.getRange(hits[j].getRow(), 9).getValue()) === evId) return { status: 'duplicate', id: id, name: p[2], event: ev };
    }
    at.appendRow([new Date(), id, p[2], ev.project, ev.location, ev.event, "'" + ev.date, h.name, evId]);
    var count = at.getRange('I:I').createTextFinder(evId).matchEntireCell(true).findAll().length;
    return { status: 'ok', id: id, name: p[2], count: count, event: ev };
  } finally { lock.releaseLock(); }
}
// Прибрати помилкову відмітку — автор заходу або адміністратор
function uncheck_(b) {
  var h = host_(b), id = txt_(b.id).toUpperCase(), evId = txt_(b.eventId);
  var er = evRow_(evId);
  if (!er) throw new Error('Захід не знайдено');
  if (norm_(sh_('Заходи').getRange(er, 12).getValue()) !== h.email && !isAdmin_(h.email)) throw new Error('Прибрати відмітку може автор заходу або адміністратор');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var at = sh_('Відвідування'), hits = at.getRange('B:B').createTextFinder(id).matchEntireCell(true).findAll();
    for (var j = hits.length - 1; j >= 0; j--) {
      var r = hits[j].getRow();
      if (txt_(at.getRange(r, 9).getValue()) === evId) {
        at.deleteRow(r);
        return { id: id, count: at.getRange('I:I').createTextFinder(evId).matchEntireCell(true).findAll().length };
      }
    }
    throw new Error('Відмітку не знайдено');
  } finally { lock.releaseLock(); }
}

var API = {
  login: login_,
  logout: function (b) { PropertiesService.getScriptProperties().deleteProperty('tok_' + txt_(b.token)); return {}; },
  me: function (b) { var h = host_(b); return { name: h.name, email: h.email, isAdmin: isAdmin_(h.email) }; },
  config: function () { return config_(); },
  events: eventsList_,
  event: eventGet_,
  saveEvent: eventSave_,
  deleteEvent: eventDelete_,
  search: search_,
  person: personGet_,
  register: register_,
  find: findMyCode_,
  checkin: checkin_,
  uncheck: uncheck_
};
