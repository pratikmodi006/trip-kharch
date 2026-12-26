/**
 * Trip Kharch: keeps one group's trip expenses in this Google Sheet.
 * Paste into Extensions > Apps Script, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 * @OnlyCurrentDoc
 */
var ID = /^[a-z0-9]{1,24}$/, HEX = /^[0-9a-f]{64}$/, MAX_ROWS = 8000;

function doGet(e) {
  var p = PropertiesService.getScriptProperties().getProperties(), v = Number(p.v || 0);
  if (e && e.parameter && Number(e.parameter.v) === v && v > 0) return out_({ ok: true, v: v, pin: !!p.pin });
  return out_({ ok: true, v: v, pin: !!p.pin, data: open_(load_()) });
}

function doPost(e) {
  var lock = LockService.getScriptLock(), r;
  try { lock.waitLock(25000); } catch (x) { return out_({ ok: false, error: 'busy' }); }
  try {
    var store = PropertiesService.getScriptProperties(), p = store.getProperties(), ask = JSON.parse(e.postData.contents);
    if (ask.setup) {
      if (p.pin) r = { ok: false, error: 'taken' };
      else if (String(ask.setup).length < 6) r = { ok: false, error: 'short' };
      else { store.setProperty('pin', hash_(String(ask.setup))); r = { ok: true, v: Number(p.v || 0), pin: true, data: open_(load_()) }; }
    } else {
      var next = apply_(load_(), ask.patch, Date.now(), function (pin) { return !!p.pin && hash_(pin) === p.pin; }), v = Number(p.v || 0) + 1;
      save_(next);
      store.setProperty('v', String(v));
      r = { ok: true, v: v, pin: !!p.pin, data: open_(next) };
    }
  } catch (x) {
    r = { ok: false, error: String(x && x.message || x) };
  } finally { lock.releaseLock(); }
  if (r.error === 'denied') Utilities.sleep(700); // slows down guessing
  return out_(r);
}

/** Someone changed the sheet by hand: open pages should load it again. */
function onEdit() {
  var s = PropertiesService.getScriptProperties();
  s.setProperty('v', String(Number(s.getProperty('v') || 0) + 1));
}

function out_(o) {
  o.app = 'trip-kharch';
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'trip-kharch:' + s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

/* The state: items and log of the first trip, t for the others, keys for password hashes. */
function empty_() { return { items: map_(), log: map_(), t: map_(), keys: map_() }; }
function map_() { return Object.create(null); }

/** What members may see: everything except the password hashes. */
function open_(s) { return { items: s.items, log: s.log, t: s.t }; }

function sheet_(name) {
  var b = SpreadsheetApp.getActiveSpreadsheet();
  return b.getSheetByName(name) || b.insertSheet(name);
}

function load_() {
  var s = empty_(), sh = sheet_('Data'), n = sh.getLastRow();
  if (n < 2) return s;
  sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (row) {
    if (!row[0]) return;
    var k = String(row[0]).split('/'), v = JSON.parse(String(row[1]));
    if (k[0] === 't') {
      var t = s.t[k[1]] || (s.t[k[1]] = { at: 0, items: map_(), log: map_() });
      if (k.length === 3) t.at = v; else t[k[2]][k[3]] = v;
    } else s[k[0]][k[1]] = v;
  });
  return s;
}

function save_(s) {
  var rows = [], add = function (p, m) { Object.keys(m).forEach(function (k) { rows.push([p + '/' + k, JSON.stringify(m[k])]); }); };
  add('items', s.items); add('log', s.log); add('keys', s.keys);
  Object.keys(s.t).forEach(function (id) { rows.push(['t/' + id + '/at', JSON.stringify(s.t[id].at)]); add('t/' + id + '/items', s.t[id].items); add('t/' + id + '/log', s.t[id].log); });
  if (rows.length > MAX_ROWS) throw new Error('full');
  write_(sheet_('Data'), ['Path (do not edit)', 'Value'], rows);
  write_(sheet_('Kharch'), ['Trip', 'Date', 'Paid by', 'Amount', 'For', 'Split between'], list_(s));
}

/** New rows go over the old ones first, so a failure half way never leaves the sheet empty. */
function write_(sh, head, rows) {
  var old = sh.getLastRow(), all = [head].concat(rows);
  if (sh.getMaxRows() < all.length) sh.insertRowsAfter(sh.getMaxRows(), all.length - sh.getMaxRows());
  sh.getRange(1, 1, all.length, head.length).setValues(all);
  if (old > all.length) sh.getRange(all.length + 1, 1, old - all.length, head.length).clearContent();
}

/** The expenses as a plain list, for reading in the sheet. */
function list_(s) {
  var rows = [], text = function (x) { x = String(x); return /^[=+\-@]/.test(x) ? "'" + x : x; };
  var trip = function (items) {
    var name = function (id) { return items[id] ? text(items[id].name) : '?'; }, title = items.trip ? text(items.trip.name) : 'Trip';
    Object.keys(items).map(function (k) { return items[k]; }).filter(function (r) { return !r.d && (r.k === 'e' || r.k === 'p'); })
      .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.t - b.t; })
      .forEach(function (r) {
        rows.push(r.k === 'e' ? [title, r.date, name(r.who), r.amt / 100, text(r.note), r['for'].map(name).join(', ')]
          : [title, r.date, name(r.from), r.amt / 100, 'Repayment', name(r.to)]);
      });
  };
  trip(s.items);
  Object.keys(s.t).forEach(function (id) { trip(s.t[id].items); });
  return rows;
}

function clean_(r, id) {
  var no = function () { throw new Error('denied'); }, str = function (v, n) { return typeof v === 'string' ? v.slice(0, n) : ''; };
  if (!r || typeof r !== 'object' || r.id !== id || typeof r.t !== 'number') no();
  var o = { id: id, k: r.k, t: r.t };
  if (r.d) o.d = 1;
  if (r.k === 'm' || r.k === 't') { if (r.k === 'm' && r.pw) o.pw = 1; o.name = str(r.name, 40); if (!o.name) no(); return o; }
  if (typeof r.amt !== 'number' || r.amt % 1 || r.amt <= 0 || r.amt > 9999999999 || !/^\d{4}-\d\d-\d\d$/.test(r.date)) no();
  o.amt = r.amt; o.date = r.date;
  if (r.k === 'e') {
    if (!ID.test(r.who) || !Array.isArray(r['for']) || !r['for'].length || r['for'].length > 200 || !r['for'].every(function (x) { return typeof x === 'string' && ID.test(x); })) no();
    o.who = r.who; o['for'] = r['for']; o.note = str(r.note, 80);
  } else if (r.k === 'p') { if (!ID.test(r.from) || !ID.test(r.to)) no(); o.from = r.from; o.to = r.to; } else no();
  return o;
}

/**
 * Applies one change, all of it or none. Rules: an expense needs the password of its payer (the old one too when it is
 * edited), renaming a member needs that member's password and a log entry, the log only grows, and the organiser's PIN
 * is needed to delete a trip, restore a backup or replace a password.
 */
function apply_(old, patch, now, pinOk) {
  var no = function () { throw new Error('denied'); }, s = JSON.parse(JSON.stringify(old)), boss = false, proved = map_();
  var fix = function (m) { return Object.assign(map_(), m); };
  s.items = fix(s.items); s.log = fix(s.log); s.keys = fix(s.keys); s.t = fix(s.t);
  Object.keys(s.t).forEach(function (k) { s.t[k].items = fix(s.t[k].items); s.t[k].log = fix(s.t[k].log); });
  if (!patch || typeof patch !== 'object') no();
  var paths = Object.keys(patch);
  paths.forEach(function (p) {
    var k = p.split('/'), v = patch[p];
    if (p === 'reset') { if (typeof v !== 'string' || !pinOk(v.slice(0, v.lastIndexOf(':')))) no(); boss = true; }
    if (k[0] === 'proof') { if (k.length !== 2 || typeof v !== 'string' || !old.keys[k[1]] || v.split(':')[0] !== old.keys[k[1]]) no(); proved[k[1]] = true; }
  });
  var may = function (m) { return boss || !old.keys[m] || proved[m]; };
  // A trip is made before its records are put in.
  paths.filter(function (p) { return /^t\/[a-z0-9]{1,24}\/at$/.test(p); }).forEach(function (p) {
    var id = p.split('/')[1];
    if (s.t[id] || typeof patch[p] !== 'number') no();
    s.t[id] = { at: patch[p], items: map_(), log: map_() };
  });
  paths.forEach(function (p) {
    var k = p.split('/'), v = patch[p], m;
    if (p === 'reset' || k[0] === 'proof' || (k[0] === 't' && k[2] === 'at' && k.length === 3)) return;
    if (p === 'items' || p === 'log') { if (v !== null || !boss) no(); s[p] = map_(); return; }
    if (k[0] === 't' && k.length === 2) { if (v !== null || !boss) no(); delete s.t[k[1]]; return; }
    if (k[0] === 'keys') { if (k.length !== 2 || !ID.test(k[1]) || !HEX.test(v) || (old.keys[k[1]] && !boss)) no(); s.keys[k[1]] = v; return; }
    var box = s, kind = k[0], id = k[1], base = '';
    if (k[0] === 't') { box = s.t[k[1]]; kind = k[2]; id = k[3]; base = 't/' + k[1] + '/'; if (!box || k.length !== 4) no(); } else if (k.length !== 2) no();
    if (kind === 'log') {
      if (!/^[a-z0-9-]{1,48}$/.test(id) || box.log[id] || !v || !/^(name|pay)$/.test(v.a) || !ID.test(v.m) || typeof v.from !== 'string' || typeof v.to !== 'string' || !may(v.m)) no();
      box.log[id] = { m: v.m, a: v.a, from: v.from.slice(0, 40), to: v.to.slice(0, 40), at: now };
      return;
    }
    if (kind !== 'items' || !ID.test(id)) no();
    var r = clean_(v, id), was = box.items[id];
    if (!boss) {
      if (was && was.k !== r.k) no();
      if (r.k === 'e' && (!may(r.who) || (was && !may(was.who)))) no();
      if (r.k === 'm' && was) {
        if (!may(id)) no();
        if (was.name !== r.name) { m = patch[base + 'log/' + id + '-' + r.t]; if (!m || m.from !== was.name || m.to !== r.name) no(); }
      }
    }
    box.items[id] = r;
  });
  return s;
}
