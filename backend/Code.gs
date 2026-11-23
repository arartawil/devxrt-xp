/**
 * DEVXRT XP — workshop attendance & points backend (Google Apps Script)
 * Paste this whole file into Extensions > Apps Script of your Google Sheet.
 * 1) Change ADMIN_PASSWORD below.  2) Run setup() once.  3) Deploy > New deployment > Web app
 *    (Execute as: Me, Who has access: Anyone) and copy the URL into site/config.js
 */
const ADMIN_PASSWORD = 'CHANGE_ME';      // كلمة سر صفحة المشرف
const CODE_WINDOW_SEC = 30;              // كل كم ثانية يتغير الكود
const CODE_GRACE_WINDOWS = 2;            // يقبل الكود الحالي + الذي قبله (دقيقة تقريبا)
const REG_GRACE_WINDOWS = 10;            // وقت أطول لأول تسجيل (5 دقائق) لأنه الطالب بيكتب رقمه
const POINTS = { FULL: 10, IN_ONLY: 5 }; // نقاط الحضور الكامل / بداية فقط

const SH = { STUDENTS: 'Students', WORKSHOPS: 'Workshops', DEVICES: 'Devices', ATT: 'Attendance', BONUS: 'Bonus', BOARD: 'Leaderboard' };
const HEADERS = {
  Students: ['StudentID', 'Name', 'Major', 'Year', 'Email'],
  Workshops: ['WorkshopID', 'Title', 'Date', 'Active'],
  Devices: ['Token', 'StudentID', 'Created'],
  Attendance: ['Timestamp', 'WorkshopID', 'StudentID', 'Name', 'Phase'],
  Bonus: ['Timestamp', 'StudentID', 'WorkshopID', 'Points', 'Reason'],
  Leaderboard: ['Rank', 'StudentID', 'Name', 'Major', 'Workshops', 'Points']
};

/* ---------- setup ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SH.STUDENTS)) {
    const imported = ss.getSheets().find(function (x) { return String(x.getRange(1, 1).getValue()) === 'StudentID'; });
    if (imported) imported.setName(SH.STUDENTS);
  }
  Object.keys(HEADERS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS[name]);
    sh.setFrozenRows(1);
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  const ws = ss.getSheetByName(SH.WORKSHOPS);
  if (ws.getLastRow() === 1) ws.appendRow(['W01', 'Game Analysis Workshop', '2026-11-25', true]);
  return 'OK';
}

/* ---------- HTTP ---------- */
function doGet(e) { return handle_(e.parameter || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents || '{}'); } catch (err) { p = {}; }
  return handle_(p);
}
function handle_(p) {
  let out;
  try {
    const fn = API[p.action];
    out = fn ? fn(p) : { ok: false, error: 'unknown_action' };
  } catch (err) {
    out = { ok: false, error: 'server', detail: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- helpers ---------- */
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function rows_(n) { const v = sheet_(n).getDataRange().getValues(); v.shift(); return v; }
function secret_() { return PropertiesService.getScriptProperties().getProperty('SECRET'); }
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function sign_(s) { return hex_(Utilities.computeHmacSha256Signature(s, secret_())).slice(0, 10); }
function nowWin_() { return Math.floor(Date.now() / 1000 / CODE_WINDOW_SEC); }
function makeCode_(wid, phase, win) { return [wid, phase, win.toString(36), sign_(wid + '|' + phase + '|' + win)].join('.'); }
function checkCode_(code, grace) {
  const parts = String(code || '').split('.');
  if (parts.length !== 4) return null;
  const wid = parts[0], phase = parts[1], win = parseInt(parts[2], 36);
  if (phase !== 'IN' && phase !== 'OUT') return null;
  if (sign_(wid + '|' + phase + '|' + win) !== parts[3]) return null;
  const now = nowWin_();
  if (win > now || now - win >= (grace || CODE_GRACE_WINDOWS)) return { expired: true };
  const w = workshop_(wid);
  if (!w || !w.active) return null;
  return { wid: wid, phase: phase, title: w.title };
}
function workshop_(wid) {
  const r = rows_(SH.WORKSHOPS).find(function (x) { return String(x[0]) === String(wid); });
  return r ? { id: String(r[0]), title: r[1], date: r[2], active: r[3] === true || String(r[3]).toUpperCase() === 'TRUE' } : null;
}
function student_(id) {
  id = String(id).trim();
  const r = rows_(SH.STUDENTS).find(function (x) { return String(x[0]) === id; });
  return r ? { id: String(r[0]), name: String(r[1]), major: r[2], year: r[3], email: r[4] } : null;
}
function shortName_(full) {
  const p = String(full).trim().split(/\s+/);
  return p.length > 1 ? p[0] + ' ' + p[p.length - 1].charAt(0) + '.' : p[0];
}
function firstName_(full) { return String(full).trim().split(/\s+/)[0]; }
function deviceStudent_(token) {
  if (!token) return null;
  const r = rows_(SH.DEVICES).find(function (x) { return String(x[0]) === String(token); });
  return r ? String(r[1]) : null;
}
function isAdmin_(p) { return String(p.password || '') === ADMIN_PASSWORD && ADMIN_PASSWORD !== 'CHANGE_ME'; }
function locked_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }

function computeBoard_() {
  const studs = {};
  rows_(SH.STUDENTS).forEach(function (r) { studs[String(r[0])] = { name: r[1], major: r[2] }; });
  const att = {}; // sid -> wid -> {IN,OUT}
  rows_(SH.ATT).forEach(function (r) {
    const sid = String(r[2]), wid = String(r[1]);
    att[sid] = att[sid] || {}; att[sid][wid] = att[sid][wid] || {};
    att[sid][wid][r[4]] = true;
  });
  const pts = {}, ws = {};
  Object.keys(att).forEach(function (sid) {
    pts[sid] = 0; ws[sid] = 0;
    Object.keys(att[sid]).forEach(function (wid) {
      const a = att[sid][wid];
      if (a.IN && a.OUT) { pts[sid] += POINTS.FULL; ws[sid]++; }
      else if (a.IN || a.OUT) { pts[sid] += POINTS.IN_ONLY; ws[sid]++; }
    });
  });
  rows_(SH.BONUS).forEach(function (r) { const sid = String(r[1]); pts[sid] = (pts[sid] || 0) + Number(r[3] || 0); ws[sid] = ws[sid] || 0; });
  const list = Object.keys(pts).filter(function (sid) { return studs[sid]; }).map(function (sid) {
    return { id: sid, name: studs[sid].name, major: studs[sid].major, workshops: ws[sid], points: pts[sid] };
  });
  list.sort(function (a, b) { return b.points - a.points || b.workshops - a.workshops; });
  let rank = 0, prev = null;
  list.forEach(function (x, i) { if (x.points !== prev) { rank = i + 1; prev = x.points; } x.rank = rank; });
  return list;
}
function writeBoard_(list) {
  const sh = sheet_(SH.BOARD);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).clearContent();
  if (list.length) sh.getRange(2, 1, list.length, 6).setValues(list.map(function (x) { return [x.rank, x.id, x.name, x.major, x.workshops, x.points]; }));
}
function myStats_(sid) {
  const list = computeBoard_();
  const me = list.find(function (x) { return x.id === sid; });
  return { points: me ? me.points : 0, rank: me ? me.rank : null, workshops: me ? me.workshops : 0, total: list.length };
}

function attend_(s, c) {
  const dup = rows_(SH.ATT).some(function (r) { return String(r[1]) === c.wid && String(r[2]) === s.id && r[4] === c.phase; });
  if (!dup) sheet_(SH.ATT).appendRow([new Date(), c.wid, s.id, s.name, c.phase]);
  const st = myStats_(s.id);
  return { ok: true, already: dup, phase: c.phase, workshop: c.title, firstName: firstName_(s.name), points: st.points, rank: st.rank, workshops: st.workshops, total: st.total };
}

/* ---------- API ---------- */
const API = {
  // public: check an ID before registering (returns first name only)
  lookup: function (p) {
    const s = student_(p.id);
    if (!s) return { ok: false, error: 'not_found' };
    return { ok: true, firstName: firstName_(s.name), major: s.major, email: s.email };
  },

  // register this phone for a student. Requires a live code => must be in the room.
  register: function (p) {
    const c = checkCode_(p.code, REG_GRACE_WINDOWS);
    if (!c) return { ok: false, error: 'bad_code' };
    if (c.expired) return { ok: false, error: 'expired_code' };
    const s = student_(p.id);
    if (!s) return { ok: false, error: 'not_found' };
    return locked_(function () {
      if (p.token && deviceStudent_(p.token)) return { ok: false, error: 'device_taken' };
      const has = rows_(SH.DEVICES).some(function (r) { return String(r[1]) === s.id; });
      if (has) return { ok: false, error: 'already_registered' };
      const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
      sheet_(SH.DEVICES).appendRow([token, s.id, new Date()]);
      const r = attend_(s, c);
      r.token = token;
      return r;
    });
  },

  // check in / out with a scanned code
  checkin: function (p) {
    const sid = deviceStudent_(p.token);
    if (!sid) return { ok: false, error: 'unknown_device' };
    const c = checkCode_(p.code);
    if (!c) return { ok: false, error: 'bad_code' };
    if (c.expired) return { ok: false, error: 'expired_code' };
    const s = student_(sid);
    return locked_(function () { return attend_(s, c); });
  },

  // student profile
  me: function (p) {
    const sid = deviceStudent_(p.token);
    if (!sid) return { ok: false, error: 'unknown_device' };
    const s = student_(sid), st = myStats_(sid);
    return { ok: true, firstName: firstName_(s.name), major: s.major, points: st.points, rank: st.rank, workshops: st.workshops, total: st.total };
  },

  // public leaderboard (short names only)
  leaderboard: function (p) {
    const list = computeBoard_().slice(0, Math.min(Number(p.limit) || 20, 50));
    return { ok: true, board: list.map(function (x) { return { rank: x.rank, name: shortName_(x.name), major: x.major, points: x.points }; }) };
  },

  /* ----- admin ----- */
  adminLogin: function (p) {
    if (!isAdmin_(p)) return { ok: false, error: 'auth' };
    return { ok: true, workshops: rows_(SH.WORKSHOPS).map(function (r) { return { id: String(r[0]), title: r[1], active: r[3] === true || String(r[3]).toUpperCase() === 'TRUE' }; }) };
  },
  adminCode: function (p) {
    if (!isAdmin_(p)) return { ok: false, error: 'auth' };
    const w = workshop_(p.wid);
    if (!w) return { ok: false, error: 'no_workshop' };
    if (!w.active) return { ok: false, error: 'inactive' };
    const phase = p.phase === 'OUT' ? 'OUT' : 'IN';
    const win = nowWin_();
    const msLeft = ((win + 1) * CODE_WINDOW_SEC * 1000) - Date.now();
    const a = rows_(SH.ATT).filter(function (r) { return String(r[1]) === w.id; });
    const ins = a.filter(function (r) { return r[4] === 'IN'; }).length, outs = a.filter(function (r) { return r[4] === 'OUT'; }).length;
    const recent = a.slice(-6).reverse().map(function (r) { return { name: shortName_(r[3]), phase: r[4] }; });
    return { ok: true, code: makeCode_(w.id, phase, win), msLeft: msLeft, ins: ins, outs: outs, recent: recent };
  },
  adminBonus: function (p) {
    if (!isAdmin_(p)) return { ok: false, error: 'auth' };
    const s = student_(p.id);
    if (!s) return { ok: false, error: 'not_found' };
    const pts = Number(p.points);
    if (!isFinite(pts) || pts === 0) return { ok: false, error: 'bad_points' };
    return locked_(function () {
      sheet_(SH.BONUS).appendRow([new Date(), s.id, String(p.wid || ''), pts, String(p.reason || '')]);
      return { ok: true, name: s.name, points: myStats_(s.id).points };
    });
  },
  adminResetDevice: function (p) {
    if (!isAdmin_(p)) return { ok: false, error: 'auth' };
    const id = String(p.id || '').trim();
    return locked_(function () {
      const sh = sheet_(SH.DEVICES), v = sh.getDataRange().getValues();
      let n = 0;
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][1]) === id) { sh.deleteRow(i + 1); n++; }
      return { ok: true, removed: n };
    });
  },
  adminBoard: function (p) {
    if (!isAdmin_(p)) return { ok: false, error: 'auth' };
    const list = computeBoard_();
    locked_(function () { writeBoard_(list); });
    return { ok: true, board: list.slice(0, 100) };
  }
};
