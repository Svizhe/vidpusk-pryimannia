/* ============================================================
   Веб-додаток «Відпуск і приймання» (сервер). Працює від імені власника таблиці.
   Файли проєкту: Code.gs (меню, аналітика), Web.gs (цей), Index.html (інтерфейс).
   ============================================================ */
var SS_ID = '1zD40oN-Z4T6zaBSE0qRK436CpDzAHIIlrQdLcbdBbJU';
var SET_SHEET = 'Налаштування';
var SET_DEFAULTS = [
  ['Запис у касовий файл', 'Ні', '«Так» — додаток сам вписує «ВЗЯТО» і «ЗАЛИШОК» у лист дня касового файла. «Ні» — пробний режим, касовий файл не чіпаємо.'],
  ['Папка касових файлів (ID)', '1EJxhXA5PpUH2XwWwg8HdYELG7PE1RyeN', 'Папка Google Диска, де лежать «Каси Приладний ММ.РРРР».'],
  ['Початок назви касового файла', 'Каси Приладний ', 'До назви додається місяць і рік, наприклад «Каси Приладний 12.2026».'],
  ['Адреса додатка (GitHub Pages)', 'https://svizhe.github.io/vidpusk-pryimannia/', 'Сторінка, яку відкривають на телефонах.'],
  ['Адреса сервера (/exec)', '', 'Заповнюється автоматично: меню «Ранок/Вечір» → «Посилання для телефонів».'],
  ['Посилання для телефонів', '', 'Заповнюється автоматично. Саме його відкривають і додають на головний екран.']
];
function settingsSheet() {
  var sh = gsSS().getSheetByName(SET_SHEET);
  if (!sh) {
    sh = gsSS().insertSheet(SET_SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['Параметр', 'Значення', 'Що це']]);
    sh.getRange(2, 1, SET_DEFAULTS.length, 3).setValues(SET_DEFAULTS);
  }
  return sh;
}
function setting(key) {
  var v = settingsSheet().getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]).trim() === key) return String(v[i][1]).trim();
  for (var j = 0; j < SET_DEFAULTS.length; j++) if (SET_DEFAULTS[j][0] === key) return SET_DEFAULTS[j][1];
  return '';
}
function setSetting(key, val) {
  var sh = settingsSheet(), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]).trim() === key) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.appendRow([key, val, '']);
}
var WD = ['Нд', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'];
var ROLE_SELLER = 'Продавець', ROLE_PACKER = 'Фасувальниця', ROLE_HEAD = 'Керівник', ROLE_RESP = 'Відповідальна особа';

/* ================= ЧИСТА ЛОГІКА (перевіряється тестом без Google) ================= */
function niceName(s) {
  s = String(s || '').trim().replace(/\.$/, '');
  if (/^(\S ){2,}\S$/.test(s)) s = s.replace(/ /g, '');
  if (s.length > 1 && s === s.toUpperCase() && s !== s.toLowerCase()) s = s.charAt(0) + s.slice(1).toLowerCase();
  return s;
}
function parseNum(v) { var n = parseFloat(String(v).replace(/\s/g, '').replace(',', '.')); return isNaN(n) ? 0 : n; }
/** Номер маршруту: 12, 12.5 або 12,5 (з «№» чи без). */
function routeNo(s) { var m = String(s || '').match(/(\d+(?:[.,]\d+)?)/); return m ? Number(m[1].replace(',', '.')) : 0; }
/** Усі маршрути в клітинці: «№3; №7», «№3 №7», «3; 7». Порожньо — порожній список (= будь-який маршрут). */
function routeList(s) {
  var t = String(s || ''), out = [], m;
  var re = t.indexOf('№') >= 0 ? /№\s*(\d+(?:[.,]\d+)?)/g : /(\d+(?:[.,]\d+)?)/g;
  while ((m = re.exec(t)) !== null) { var n = Number(m[1].replace(',', '.')); if (n && out.indexOf(n) < 0) out.push(n); }
  return out;
}
/** Дні виїзду з клітинки «Ср, Вс» (Вс = Нд). Порожньо — щодня. */
function daysOf(s) {
  var m = String(s || '').match(/Пн|Вт|Ср|Чт|Пт|Сб|Нд|Вс/g) || [], out = [];
  m.forEach(function (d) { d = d === 'Вс' ? 'Нд' : d; if (out.indexOf(d) < 0) out.push(d); });
  return out;
}
function parseItems(rows) {
  var out = [];
  rows.forEach(function (r) {
    var id = Number(r[0]);
    if (!id || !r[2]) return;
    var u = String(r[3] || '').trim().toLowerCase();
    out.push({id: id, name: niceName(r[2]), u: u === 'грн' ? 'грн' : (u === 'кг' ? 'кг' : (u === 'л' ? 'л' : 'шт')), price: parseNum(r[9]), tare: 0});
  });
  return out;
}
function roundRec(v, u) { return u === 'кг' ? Math.ceil(v * 2) / 2 : Math.ceil(v); }
/** Рекомендація: середнє «продано» за останні до 4 однакових днів тижня цього маршруту +5%; якщо 2+ рази продано в нуль, то +20%. */
function computeRec(baseRows, route, wd, items) {
  var mine = baseRows.filter(function (r) { return r.route === '№' + route && r.wd === wd; });
  var dates = [];
  mine.forEach(function (r) { if (dates.indexOf(r.date) < 0) dates.push(r.date); });
  dates.sort(function (a, b) { return dkey(a) < dkey(b) ? 1 : -1; });
  dates = dates.slice(0, 4);
  var rec = {};
  if (!dates.length) return rec;
  items.forEach(function (it) {
    var vals = [], zero = 0;
    dates.forEach(function (d) {
      var row = mine.filter(function (r) { return r.date === d && r.no === it.id; })[0];
      if (row) { vals.push(row.sold); if (row.taken > 0 && row.ret === 0) zero++; }
    });
    if (!vals.length) return;
    var avg = vals.reduce(function (a, b) { return a + b; }, 0) / vals.length;
    if (avg <= 0) return;
    rec[it.id] = roundRec(avg * (zero >= 2 ? 1.2 : 1.05), it.u);
  });
  return rec;
}
function takenOf(st, id) { return (Number(st.m && st.m[id]) || 0) + (Number(st.dov && st.dov[id]) || 0); }
function r2(x) { return Math.round(x * 100) / 100; }
/** Рядки для листа «База» за станом маршруту. */
function baseRowsFromState(date, wd, route, seller, st, items, prices) {
  var out = [];
  items.forEach(function (it) {
    var t = takenOf(st, it.id);
    if (t <= 0) return;
    var ret = st.e && st.e[it.id] !== undefined ? Number(st.e[it.id]) : 0;
    var sold = r2(t - ret);
    var price = prices && prices[it.id] !== undefined ? Number(prices[it.id]) : it.price;
    out.push([date, wd, '№' + route, seller, it.id, it.name, it.u.toUpperCase(), r2(t), r2(ret), sold, price, Math.round(sold * price), '']);
  });
  return out;
}
function stageSig(st) {
  return JSON.stringify([st.m, st.dov, st.e, !!st.released, !!st.accepted]);
}
function canSee(user, route) {
  if (user.role !== ROLE_SELLER) return true;
  var mine = routeList(user.route);
  return mine.length === 0 || mine.indexOf(Number(route)) >= 0;
}

/** Ядро API. D — сховище (Google або тестове). */
function makeApi(D) {
  function fail(code) { return {ok: false, err: code}; }
  function usersList() { return D.users(); }
  function publicUser(u) { return {name: u.name, role: u.role, route: routeList(u.route)}; }
  function bundle(user) {
    var t = D.today();
    var items = D.items();
    var routeRows = D.routes().map(function (x) { return typeof x === 'object' ? x : {no: x, days: []}; });
    routeRows.sort(function (a, b) { return a.no - b.no; });
    var routes = routeRows.map(function (x) { return x.no; });
    var all = D.loadStates(t.date);
    var states = {};
    Object.keys(all).forEach(function (k) { if (canSee(user, k)) states[k] = all[k]; });
    var base = D.baseRows();
    var rec = {};
    routes.forEach(function (no) {
      if (!canSee(user, no)) return;
      rec[no] = computeRec(base, no, t.wd, items);
    });
    var vis = routes.filter(function (no) { return canSee(user, no); });
    /* «Сьогодні»: маршрути, що їдуть у цей день тижня (порожні дні = щодня), та ті, по яких уже є дані за сьогодні. */
    var today = routeRows.filter(function (x) {
      return canSee(user, x.no) && (!x.days.length || x.days.indexOf(t.wd) >= 0 || all[x.no]);
    }).map(function (x) { return x.no; });
    return {ok: true, pinbook: pinbook(user), user: publicUser(user), date: t.date, wd: t.wd, items: items, routes: vis, today: today, states: states, rec: rec};
  }
  function loginH(h) {
    var hit = usersList().filter(function (u) { return u.active && u.status === 'Встановлено' && D.getPin(u.name) === h; })[0];
    if (!hit) return fail('badpin');
    var token = D.newToken(publicUser(hit));
    var b = bundle(hit); b.token = token; return b;
  }
  function login(pin) { return loginH(D.hash(pin)); }
  /** Книга PIN для перевірки без інтернету: фасувальниця і керівник бачать усіх, продавець — лише себе. */
  function pinbook(user) {
    return usersList().filter(function (u) {
      if (!u.active || u.status !== 'Встановлено' || !D.getPin(u.name)) return false;
      return user.role === ROLE_SELLER ? u.name === user.name : true;
    }).map(function (u) { return {n: u.name, role: u.role, h: D.getPin(u.name)}; });
  }
  var A = {};
  A.init = function () {
    var t = D.today();
    var pending = usersList().filter(function (u) { return u.active && u.status !== 'Встановлено'; }).map(function (u) { return {name: u.name, role: u.role}; });
    return {ok: true, date: t.date, pending: pending};
  };
  A.loginh = function (d) { return /^[0-9a-f]{64}$/.test(String(d.h)) ? loginH(String(d.h)) : fail('badpin'); };
  A.login = function (d) { return /^\d{4}$/.test(String(d.pin)) ? login(String(d.pin)) : fail('badpin'); };
  A.setpin = function (d) {
    var pin = String(d.pin);
    if (!/^\d{4}$/.test(pin)) return fail('format');
    var us = usersList();
    var me = us.filter(function (u) { return u.name === d.name && u.active && u.status !== 'Встановлено'; })[0];
    if (!me) return fail('notallowed');
    var h = D.hash(pin);
    var busy = us.some(function (u) { return u.name !== me.name && u.status === 'Встановлено' && D.getPin(u.name) === h; });
    if (busy) return fail('busy');
    D.setPin(me.name, h);
    D.setPinStatus(me.name, 'Встановлено');
    return login(pin);
  };
  A.check = function (d, user) {
    var h = D.hash(String(d.pin));
    var roles = d.roles || [];
    var hit = usersList().filter(function (u) {
      if (!u.active || u.status !== 'Встановлено' || D.getPin(u.name) !== h) return false;
      if (roles.indexOf(u.role) < 0) return false;
      if (u.role === ROLE_SELLER && (!d.seller || u.name !== String(d.seller))) return false;
      return true;
    })[0];
    return hit ? {ok: true, name: hit.name, role: hit.role} : fail('badpin');
  };
  A.states = function (d, user) { var b = bundle(user); return {ok: true, states: b.states, pinbook: b.pinbook, rec: b.rec}; };
  A.save = function (d, user) {
    var route = Number(d.route);
    if (!route || !canSee(user, route)) return fail('forbidden');
    var t = D.today();
    var prev = D.loadStates(t.date)[route] || null;
    var st = d.st || {};
    var sig = stageSig(st), prevSig = prev ? stageSig(prev.st) : '';
    D.saveState(t.date, route, {st: st, seller: d.seller || '', driver: d.driver || '', prices: d.prices || {}});
    var warn = [];
    if (sig !== prevSig && (st.released || st.accepted)) {
      var items = D.items();
      var taken = {}, left = {};
      items.forEach(function (it) { var tk = takenOf(st, it.id); if (tk > 0) { taken[it.id] = r2(tk); if (st.accepted && st.e && st.e[it.id] !== undefined) left[it.id] = r2(Number(st.e[it.id])); } });
      try { D.cashWrite(t, route, taken, st.accepted ? left : null); } catch (e) { warn.push('Касовий файл: ' + e.message); }
      if (st.accepted) {
        try { D.baseReplace(t.date, route, baseRowsFromState(t.date, t.wd, route, d.seller || '', st, items, d.prices)); } catch (e) { warn.push('База: ' + e.message); }
      }
    }
    if ((st.cashDone && !(prev && prev.st.cashDone)) || (st.cashRecv && !(prev && prev.st.cashRecv))) {
      try { D.cashLog(t.date, route, d.seller || '', d.sum || 0, st); } catch (e) { warn.push('Каса: ' + e.message); }
    }
    return {ok: true, warn: warn};
  };
  A.help = function (d, user) {
    var t = D.today();
    D.helpAppend([t.date + ' ' + t.time, 'Приладна', d.route ? '№' + d.route : '—', user.name, d.type || 'Проблема', String(d.text || '').slice(0, 1500)]);
    return {ok: true};
  };
  return {
    handle: function (req) {
      var action = req.action;
      if (action === 'init' || action === 'login' || action === 'loginh' || action === 'setpin') return A[action](req);
      var user = D.getToken(req.token);
      if (!user) return fail('session');
      if (!A[action]) return fail('noaction');
      return A[action](req, user);
    }
  };
}

/* ================= GOOGLE-СХОВИЩЕ ================= */
function gsSS() { return SpreadsheetApp.openById(SS_ID); }
function gsSheet(name, hidden, header) {
  var s = gsSS().getSheetByName(name);
  if (!s) { s = gsSS().insertSheet(name); if (header) s.getRange(1, 1, 1, header.length).setValues([header]); if (hidden) s.hideSheet(); }
  return s;
}
function gsDateStr(d) { return ('0' + d.getDate()).slice(-2) + '.' + ('0' + (d.getMonth() + 1)).slice(-2) + '.' + d.getFullYear(); }
function gsNow() { return new Date(Utilities.formatDate(new Date(), gsSS().getSpreadsheetTimeZone(), "yyyy/MM/dd HH:mm:ss")); }
function findCashFile(d) {
  var name = setting('Початок назви касового файла') + ('0' + (d.getMonth() + 1)).slice(-2) + '.' + d.getFullYear();
  var it = DriveApp.getFolderById(setting('Папка касових файлів (ID)')).getFilesByName(name);
  if (!it.hasNext()) throw new Error('не знайдено файл «' + name + '» у папці');
  return SpreadsheetApp.open(it.next());
}
function gsStore() {
  var cache = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
  return {
    today: function () { var d = gsNow(); return {date: gsDateStr(d), wd: WD[d.getDay()], day: d.getDate(), time: ('0' + d.getHours()).slice(-2) + ':' + ('0' + d.getMinutes()).slice(-2), obj: d}; },
    hash: function (pin) {
      var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'szf|' + pin);
      return b.map(function (x) { return ('0' + (x < 0 ? x + 256 : x).toString(16)).slice(-2); }).join('');
    },
    users: function () {
      var v = gsSheet('Користувачі').getDataRange().getValues(), out = [];
      for (var i = 1; i < v.length; i++) {
        if (!v[i][0]) continue;
        out.push({row: i + 1, name: String(v[i][0]).trim(), role: String(v[i][1]).trim(), route: String(v[i][2] || ''), active: String(v[i][3]).trim() === 'Так', status: String(v[i][4]).trim()});
      }
      return out;
    },
    getPin: function (name) { return props.getProperty('pin|' + name) || ''; },
    setPin: function (name, h) { props.setProperty('pin|' + name, h); },
    setPinStatus: function (name, status) {
      var sh = gsSheet('Користувачі'), v = sh.getDataRange().getValues();
      for (var i = 1; i < v.length; i++) if (String(v[i][0]).trim() === name) { sh.getRange(i + 1, 5).setValue(status); return; }
    },
    newToken: function (u) { var t = Utilities.getUuid(); cache.put('t:' + t, JSON.stringify(u), 21600); return t; },
    getToken: function (t) { var s = t ? cache.get('t:' + t) : null; return s ? JSON.parse(s) : null; },
    items: function () {
      var c = cache.get('items'); if (c) return JSON.parse(c);
      var f = findCashFile(gsNow());
      var items = parseItems(f.getSheetByName('Лист корекції').getRange(3, 1, 70, 10).getValues());
      var tv = gsSheet('ТАРА').getDataRange().getValues(), col = -1;
      for (var j = 0; j < tv[0].length; j++) if (String(tv[0][j]).toLowerCase().indexOf('віднімання') >= 0) col = j;
      if (col >= 0) items.forEach(function (it) { for (var i = 1; i < tv.length; i++) if (Number(tv[i][0]) === it.id) it.tare = parseNum(tv[i][col]); });
      cache.put('items', JSON.stringify(items), 600);
      return items;
    },
    routes: function () {
      var v = gsSheet('Маршрути').getDataRange().getValues(), out = [];
      for (var i = 1; i < v.length; i++) { var n = routeNo(v[i][0]); if (n) out.push({no: n, days: daysOf(v[i][3])}); }
      return out;
    },
    baseRows: function () { return readBase(gsSheet('База').getDataRange().getValues()); },
    loadStates: function (date) {
      var sh = gsSheet('Стан', true, ['Ключ', 'Дата', 'Маршрут', 'JSON', 'Оновлено', 'Продавець', 'Водій']);
      var v = sh.getDataRange().getValues(), out = {};
      for (var i = 1; i < v.length; i++) if (v[i][1] === date) { var o = JSON.parse(v[i][3]); out[Number(String(v[i][2]).replace(',', '.'))] = o; }
      return out;
    },
    saveState: function (date, route, o) {
      var lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        var sh = gsSheet('Стан', true, ['Ключ', 'Дата', 'Маршрут', 'JSON', 'Оновлено', 'Продавець', 'Водій']);
        var key = date + '|' + route, v = sh.getDataRange().getValues(), row = -1;
        for (var i = 1; i < v.length; i++) if (v[i][0] === key) { row = i + 1; break; }
        var line = [key, date, route, JSON.stringify(o), new Date(), o.seller, o.driver];
        if (row < 0) { row = sh.getLastRow() + 1; sh.getRange(row, 2, 1, 1).setNumberFormat('@'); }
        sh.getRange(row, 2).setNumberFormat('@');
        sh.getRange(row, 1, 1, 7).setValues([line]);
      } finally { lock.releaseLock(); }
    },
    baseReplace: function (date, route, rows) {
      var lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        var sh = gsSheet('База'), v = sh.getDataRange().getValues(), keep = [];
        for (var i = 1; i < v.length; i++) {
          if (v[i][0] && dstr(v[i][0]) === date && String(v[i][2]) === '№' + route && String(v[i][12]) !== 'приклад') continue;
          keep.push(v[i]);
        }
        var all = keep.concat(rows);
        if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 13).clearContent();
        if (all.length) {
          var dates = all.map(function (r) { return [r[0]]; });
          sh.getRange(2, 1, all.length, 13).setValues(all);
        }
      } finally { lock.releaseLock(); }
    },
    cashWrite: function (t, route, taken, left) {
      if (setting('Запис у касовий файл') !== 'Так') return;
      var f = findCashFile(t.obj), sh = f.getSheetByName(String(t.day));
      if (!sh) throw new Error('немає листа «' + t.day + '»');
      var lastCol = sh.getLastColumn(), row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
      var target = -1, free = -1;
      for (var c = 0; c + 4 < row1.length; c += 11) {
        var v = String(row1[c + 3] || '').replace(/\s/g, '').replace(',', '.');
        if (v === 'Маршрут№' + route) { target = c; break; }
        if (!v && free < 0) free = c;
      }
      if (target < 0) {
        if (free < 0) throw new Error('немає вільного блоку маршруту на листі «' + t.day + '»');
        sh.getRange(1, free + 4).setValue('Маршрут №' + route); target = free;
      }
      var ids = sh.getRange(3, target + 1, 70, 1).getValues();
      var rng = sh.getRange(3, target + 4, 70, 2), vals = rng.getValues();
      for (var i = 0; i < 70; i++) {
        var id = Number(ids[i][0]);
        if (!id) continue;
        if (taken[id] !== undefined) vals[i][0] = taken[id];
        if (left && left[id] !== undefined) vals[i][1] = left[id];
      }
      rng.setValues(vals);
    },
    cashLog: function (date, route, seller, sum, st) {
      var sh = gsSheet('Каса');
      var bills = st.bills || {}, fact = 0;
      Object.keys(bills).forEach(function (n) { fact += Number(n) * (Number(bills[n]) || 0); });
      var exp = Number(st.exp) || 0, diff = st.cashDone ? fact + exp - sum : '';
      var v = sh.getDataRange().getValues(), row = -1;
      for (var i = 1; i < v.length; i++) if (dstr(v[i][0]) === date && String(v[i][2]) === '№' + route) row = i + 1;
      if (row < 0) row = sh.getLastRow() + 1;
      var c = function (n) { return Number(bills[n]) || ''; };
      var d = gsNow(), time = ('0' + d.getHours()).slice(-2) + ':' + ('0' + d.getMinutes()).slice(-2);
      sh.getRange(row, 1, 1, 2).setNumberFormat('@');
      sh.getRange(row, 1, 1, 19).setValues([[date, time, '№' + route, seller, sum, exp || '', st.expWhy || '', st.cashDone ? fact : '', diff,
        c(1000), c(500), c(200), c(100), c(50), c(20), c(1), st.cashRecv ? 'гроші отримав керівник' : 'чекає підтвердження керівника', '', st.cashDone ? 'Так' : 'Ні']]);
    },
    helpAppend: function (row) { gsSheet('Звернення').appendRow(row); }
  };
}

/* ================= ВХІДНІ ТОЧКИ ================= */
function doGet() {
  return ContentService.createTextOutput('Сервер «Відпуск і приймання» працює. Відкривайте додаток за посиланням з меню «Ранок/Вечір» → «Посилання для телефонів».');
}
/** Єдина точка, яку викликає додаток на телефоні (POST, текст JSON). */
function doPost(e) {
  var out;
  try { out = JSON.stringify(makeApi(gsStore()).handle(JSON.parse(e.postData.contents))); }
  catch (err) { out = JSON.stringify({ok: false, err: 'server', msg: String(err && err.message || err)}); }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}
/** Меню «Ранок/Вечір» → «Посилання для телефонів»: сама складає посилання і записує його в «Налаштування». */
function showLinks() {
  var exec = ScriptApp.getService().getUrl();
  if (!exec) { SpreadsheetApp.getUi().alert('Спочатку зробіть розгортання: Розширення → Apps Script → Розгорнути → Нове розгортання → Веб-додаток.'); return; }
  var site = setting('Адреса додатка (GitHub Pages)');
  var link = site + (site.indexOf('?') < 0 ? '?s=' : '&s=') + encodeURIComponent(exec);
  setSetting('Адреса сервера (/exec)', exec);
  setSetting('Посилання для телефонів', link);
  SpreadsheetApp.getUi().alert('Посилання для телефонів (також записано в листі «Налаштування»):\n\n' + link);
}

if (typeof module !== 'undefined') module.exports = {routeList: routeList, daysOf: daysOf, makeApi: makeApi, parseItems: parseItems, computeRec: computeRec, baseRowsFromState: baseRowsFromState, niceName: niceName, routeNo: routeNo};
