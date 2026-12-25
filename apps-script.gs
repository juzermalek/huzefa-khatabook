// HUZEFA KHATABOOK – Google Sheet storage
// SETUP (once, in Huzefa's Google account):
// 1. Open a new Google Sheet (sheets.new). Name it "HUZEFA KHATABOOK".
// 2. Extensions > Apps Script. Delete everything there and paste this whole file.
// 3. Change KEY below to a secret word (the app asks for the same word).
// 4. At the top pick the function "setup" and press Run. Allow the permissions
//    (Advanced > Go to project > Allow). It creates the tabs.
// 5. Deploy > New deployment > gear icon > Web app.
//    Execute as: Me.  Who has access: Anyone.  Press Deploy.
//    Copy the "Web app" URL (ends with /exec) and paste it in the app (Settings > Google Sheet).
// Updating the code later: Deploy > Manage deployments > pencil > Version: New version > Deploy (same URL).
//
// Tabs: "Entries" (every entry, one row each) · "Parties" (balances) · "Summary".
// You may edit Details / amounts / dates in the Entries tab, or add new rows (fill Date, Party,
// Details and You Gave or You Got; leave the ID columns empty). The app picks them up when opened.
// Do not change the ID columns of existing rows.

const KEY = 'CHANGE-ME';

const E_HEAD = ['Date', 'Party', 'Details', 'You Gave (−)', 'You Got (+)', 'Party ID', 'Entry ID', 'Order'];
const P_HEAD = ['Party', 'Phone', 'Balance', 'Status', 'Total Gave', 'Total Got', 'Entries', 'Last Entry', 'Opening', 'Party ID', 'Created'];

function ss_() { return SpreadsheetApp.getActive(); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }

function sheet_(name, head) {
  const ss = ss_();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1c2b3a').setFontColor('#ffffff');
    s.setFrozenRows(1);
  }
  return s;
}
function E_() {
  const s = sheet_('Entries', E_HEAD);
  return s;
}
function P_() { return sheet_('Parties', P_HEAD); }

function setup() {
  const e = E_(), p = P_(); sheet_('Summary', ['HUZEFA KHATABOOK']);
  e.getRange('A:A').setNumberFormat('dd-mmm-yyyy');
  e.getRange('D:E').setNumberFormat('#,##,##0.00');
  e.getRange('F:H').setNumberFormat('@');
  e.setColumnWidth(2, 180); e.setColumnWidth(3, 320);
  p.getRange('J:J').setNumberFormat('@');
  p.setColumnWidth(1, 200);
  const first = ss_().getSheets()[0];
  if (['Entries', 'Parties', 'Summary'].indexOf(first.getName()) < 0 && first.getLastRow() === 0) ss_().deleteSheet(first);
  Logger.log('Ready: ' + ss_().getUrl());
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function iso_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[0];
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/); if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
}
function date_(iso) { const a = iso.split('-'); return new Date(+a[0], +a[1] - 1, +a[2]); }
function num_(v) { const n = parseFloat(String(v).replace(/[₹,\s]/g, '')); return isFinite(n) ? Math.round(n * 100) / 100 : 0; }

// ---------- read everything ----------
function readParties_() {
  const s = P_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, P_HEAD.length).getValues().filter(function (r) { return r[0] !== '' || r[9] !== ''; })
    .map(function (r) { return { id: String(r[9] || ''), name: String(r[0]).trim(), phone: String(r[1] || ''), opening: num_(r[8]), created: r[10] ? iso_(r[10]) : '' }; });
}
function readEntries_() {
  const s = E_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, E_HEAD.length).getValues();
}
function readAll_() {
  let parties = readParties_(), fixP = false;
  parties.forEach(function (p) { if (!p.id) { p.id = uid_(); fixP = true; } if (!p.created) p.created = iso_(new Date()); });
  const byName = {}; parties.forEach(function (p) { byName[p.name.toLowerCase()] = p; });
  const byId = {}; parties.forEach(function (p) { byId[p.id] = p; });
  const rows = readEntries_(); let fixE = false;
  const entries = [];
  rows.forEach(function (r, i) {
    const gave = num_(r[3]), got = num_(r[4]);
    if (!gave && !got && !r[2] && !r[1]) return; // blank row
    let pid = String(r[5] || ''), eid = String(r[6] || '');
    if (!pid || !byId[pid]) {
      const name = String(r[1] || 'Unknown').trim(), k = name.toLowerCase();
      let p = byName[k];
      if (!p) { p = { id: uid_(), name: name, phone: '', opening: 0, created: iso_(r[0]) }; parties.push(p); byName[k] = p; byId[p.id] = p; fixP = true; }
      pid = p.id; r[5] = pid; fixE = true;
    }
    if (!eid) { eid = uid_(); r[6] = eid; fixE = true; }
    if (r[7] === '' || r[7] === null) { r[7] = String(Date.now() + i); fixE = true; }
    entries.push({ id: eid, pid: pid, date: iso_(r[0]), type: gave ? 'gave' : 'got', amount: gave || got, note: String(r[2] || ''), ts: Number(r[7]) || 0 });
  });
  if (fixE) E_().getRange(2, 1, rows.length, E_HEAD.length).setValues(rows);
  if (fixP) writeParties_(parties, entries);
  return { parties: parties, entries: entries };
}

// ---------- write ----------
function eRow_(e, pname) {
  return [date_(e.date), pname, e.note || '', e.type === 'gave' ? e.amount : '', e.type === 'got' ? e.amount : '', String(e.pid), String(e.id), String(e.ts == null ? Date.now() : e.ts)];
}
function writeAllEntries_(entries, parties) {
  const s = E_(), pn = {}; parties.forEach(function (p) { pn[p.id] = p.name; });
  entries = entries.slice().sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.ts || 0) - (b.ts || 0); });
  const n = s.getLastRow(); if (n > 1) s.getRange(2, 1, n - 1, E_HEAD.length).clearContent();
  if (entries.length) s.getRange(2, 1, entries.length, E_HEAD.length).setValues(entries.map(function (e) { return eRow_(e, pn[e.pid] || ''); }));
}
function writeParties_(parties, entries) {
  const t = {}; parties.forEach(function (p) { t[p.id] = { g: 0, r: 0, c: 0, last: '' }; });
  entries.forEach(function (e) { const x = t[e.pid]; if (!x) return; if (e.type === 'gave') x.g += e.amount; else x.r += e.amount; x.c++; if (e.date > x.last) x.last = e.date; });
  const rows = parties.map(function (p) {
    const x = t[p.id], bal = Math.round(((p.opening || 0) + x.g - x.r) * 100) / 100;
    return [p.name, p.phone || '', Math.abs(bal), bal > 0 ? "You'll get" : bal < 0 ? "You'll give" : 'Settled', x.g, x.r, x.c, x.last ? date_(x.last) : '', p.opening || 0, p.id, p.created ? date_(p.created) : ''];
  }).sort(function (a, b) { return String(a[0]).localeCompare(String(b[0])); });
  const s = P_(), n = s.getLastRow();
  if (n > 1) s.getRange(2, 1, n - 1, P_HEAD.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, P_HEAD.length).setValues(rows);
  s.getRange('C:C').setNumberFormat('#,##,##0.00'); s.getRange('E:F').setNumberFormat('#,##,##0.00'); s.getRange('H:H').setNumberFormat('dd-mmm-yyyy'); s.getRange('K:K').setNumberFormat('dd-mmm-yyyy');
  // Summary
  let get = 0, give = 0; rows.forEach(function (r) { if (r[3] === "You'll get") get += r[2]; else if (r[3] === "You'll give") give += r[2]; });
  const sm = sheet_('Summary', ['HUZEFA KHATABOOK']);
  sm.clearContents();
  sm.getRange(1, 1, 6, 2).setValues([['HUZEFA KHATABOOK', ''], ["You'll get (total)", get], ["You'll give (total)", give], ['Parties', parties.length], ['Entries', entries.length], ['Updated', new Date()]]);
  sm.getRange('B2:B3').setNumberFormat('₹#,##,##0.00'); sm.getRange('A1').setFontWeight('bold').setFontSize(14);
}

function findRow_(s, col, id) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const v = s.getRange(2, col, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(id)) return i + 2;
  return -1;
}

function apply_(ops) {
  let parties = readParties_(); const pById = {}; parties.forEach(function (p) { pById[p.id] = p; });
  const s = E_();
  ops.forEach(function (o) {
    if (o.op === 'replaceAll') {
      parties = o.parties.map(function (p) { return { id: p.id, name: p.name, phone: p.phone || '', opening: p.opening || 0, created: p.created || '' }; });
      parties.forEach(function (p) { pById[p.id] = p; });
      writeParties_(parties, []);
      writeAllEntries_(o.entries, parties);
    } else if (o.op === 'party') {
      const p = o.p, old = pById[p.id];
      if (old) { const renamed = old.name !== p.name; old.name = p.name; old.phone = p.phone || ''; old.opening = p.opening || 0;
        if (renamed) { const n = s.getLastRow(); if (n > 1) { const v = s.getRange(2, 2, n - 1, 5).getValues(); let ch = false;
          v.forEach(function (r) { if (String(r[4]) === p.id) { r[0] = p.name; ch = true; } }); if (ch) s.getRange(2, 2, n - 1, 5).setValues(v); } } }
      else { const np = { id: p.id, name: p.name, phone: p.phone || '', opening: p.opening || 0, created: p.created || '' }; parties.push(np); pById[p.id] = np; }
    } else if (o.op === 'delParty') {
      parties = parties.filter(function (p) { return p.id !== o.id; }); delete pById[o.id];
      const n = s.getLastRow(); if (n > 1) { const v = s.getRange(2, 1, n - 1, E_HEAD.length).getValues();
        const keep = v.filter(function (r) { return String(r[5]) !== o.id; });
        if (keep.length !== v.length) { s.getRange(2, 1, n - 1, E_HEAD.length).clearContent(); if (keep.length) s.getRange(2, 1, keep.length, E_HEAD.length).setValues(keep); } }
    } else if (o.op === 'entry') {
      const e = o.e, row = findRow_(s, 7, e.id), pn = (pById[e.pid] || {}).name || '';
      if (row > 0) s.getRange(row, 1, 1, E_HEAD.length).setValues([eRow_(e, pn)]);
      else s.appendRow(eRow_(e, pn));
    } else if (o.op === 'delEntry') {
      const row = findRow_(s, 7, o.id); if (row > 0) s.deleteRow(row);
    }
  });
  return parties;
}

function doGet(e) {
  if ((e.parameter || {}).k !== KEY) return out_({ error: 'Wrong key' });
  const d = readAll_();
  return out_({ ok: true, parties: d.parties, entries: d.entries, sheet: ss_().getUrl() });
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.k !== KEY) return out_({ error: 'Wrong key' });
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const parties = apply_(d.ops || []);
    writeParties_(parties, []);          // save new/renamed parties first
    const all = readAll_();
    writeParties_(all.parties, all.entries); // balances + Summary
    return out_({ ok: true, done: (d.ops || []).map(function (o) { return o.qid; }), entries: all.entries.length, sheet: ss_().getUrl() });
  } finally { lock.releaseLock(); }
}
