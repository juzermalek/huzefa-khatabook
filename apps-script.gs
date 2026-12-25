// HUZEFA KHATABOOK – Google Sheet storage (v2, fast sync)
// SETUP (once, in Huzefa's Google account):
// 1. Open a new Google Sheet (sheets.new). Name it "HUZEFA KHATABOOK".
// 2. Extensions > Apps Script. Delete everything there and paste this whole file.
// 3. Change KEY below to a secret word (the app asks for the same word).
// 4. At the top pick the function "setup" and press Run. Allow the permissions
//    (Advanced > Go to project > Allow). It creates the tabs.
// 5. Deploy > New deployment > gear icon > Web app.
//    Execute as: Me.  Who has access: Anyone.  Press Deploy.
//    Copy the "Web app" URL (ends with /exec) and paste it in the app (Settings > Google Sheet).
// UPDATING the code later (keeps the same link):
//    paste the new code (keep your KEY), Save, then Deploy > Manage deployments > pencil (Edit)
//    > Version: "New version" > Deploy.
//
// Tabs: "Entries" (every entry, one row each) · "Parties" (balances, auto formulas) · "Summary".
// You may edit Details / amounts / dates in the Entries tab, or add new rows (fill Date, Party,
// Details and You Gave or You Got; leave the ID columns empty). The app picks them up.
// Do not change the ID columns of existing rows. The "_log" tab is used for fast sync; leave it.
// "Recycle Bin" keeps every deleted entry/party and the old version of every edited entry (restore from the app).

const KEY = 'CHANGE-ME';

const E_HEAD = ['Date', 'Party', 'Details', 'You Gave (−)', 'You Got (+)', 'Party ID', 'Entry ID', 'Order'];
const P_HEAD = ['Party', 'Phone', 'Balance', 'Status', 'Total Gave', 'Total Got', 'Entries', 'Last Entry', 'Opening', 'Party ID', 'Created'];
const NE = E_HEAD.length, NP = P_HEAD.length;
const LOG_KEEP = 2000;

function ss_() { return SpreadsheetApp.getActive(); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }
function props_() { return PropertiesService.getScriptProperties(); }
function rev_() { return Number(props_().getProperty('REV') || 0); }

function sheet_(name, head) {
  const ss = ss_();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    if (head) {
      s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1c2b3a').setFontColor('#ffffff');
      s.setFrozenRows(1);
    }
  }
  return s;
}
function E_() { return sheet_('Entries', E_HEAD); }
function P_() { return sheet_('Parties', P_HEAD); }
function L_() { return sheet_('_log', ['rev', 'change']); }
const B_HEAD = ['Deleted At', 'What', 'Date', 'Party', 'Details', 'You Gave (−)', 'You Got (+)', 'Party ID', 'Entry ID', 'Order', 'Phone', 'Opening', 'Bin ID'];
const NB = B_HEAD.length;
function B_() { return sheet_('Recycle Bin', B_HEAD); }

function setup() {
  const e = E_(), p = P_(); sheet_('Summary', null); L_();
  e.getRange('A:A').setNumberFormat('dd-mmm-yyyy');
  e.getRange('D:E').setNumberFormat('#,##,##0.00');
  e.getRange('F:H').setNumberFormat('@');
  e.setColumnWidth(2, 180); e.setColumnWidth(3, 320);
  p.getRange('J:J').setNumberFormat('@');
  p.setColumnWidth(1, 200);
  const first = ss_().getSheets()[0];
  if (['Entries', 'Parties', 'Summary', '_log'].indexOf(first.getName()) < 0 && first.getLastRow() === 0) ss_().deleteSheet(first);
  writeParties_(readParties_());
  Logger.log('Ready: ' + ss_().getUrl());
}

// A person typing in the sheet -> the app reloads everything on its next sync.
function onEdit(e) {
  try {
    const n = e && e.range ? e.range.getSheet().getName() : '';
    if (n === 'Entries' || n === 'Parties') bump_([{ op: 'full' }], true);
  } catch (err) {}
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
function find_(s, col, id) {
  if (s.getLastRow() < 2) return -1;
  const r = s.getRange(2, col, s.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return r ? r.getRow() : -1;
}

// ---------- change log (for fast sync) ----------
function bump_(ops, noLock) {
  const lock = noLock ? null : LockService.getScriptLock(); if (lock) lock.waitLock(20000);
  try {
    const rev = rev_() + 1;
    props_().setProperty('REV', String(rev));
    const full = ops.some(function (o) { return o.op === 'full' || o.op === 'replaceAll'; });
    const rows = full ? [[rev, '{"op":"full"}']] : ops.map(function (o) { return [rev, JSON.stringify(o)]; });
    const L = L_();
    L.getRange(L.getLastRow() + 1, 1, rows.length, 2).setValues(rows);
    const n = L.getLastRow() - 1;
    if (n > LOG_KEEP + 500) L.deleteRows(2, n - LOG_KEEP);
    return rev;
  } finally { if (lock) lock.releaseLock(); }
}
function changesSince_(since) {
  const L = L_(), n = L.getLastRow() - 1;
  if (n < 1) return null;
  const v = L.getRange(2, 1, n, 2).getValues();
  if (Number(v[0][0]) > since + 1) return null; // too old -> full reload
  const ops = [];
  for (let i = 0; i < v.length; i++) {
    if (Number(v[i][0]) <= since) continue;
    const o = JSON.parse(v[i][1]);
    if (o.op === 'full') return null;
    ops.push(o);
  }
  return ops;
}

// ---------- read everything ----------
function readParties_() {
  const s = P_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, NP).getValues().filter(function (r) { return r[0] !== '' || r[9] !== ''; })
    .map(function (r) { return { id: String(r[9] || ''), name: String(r[0]).trim(), phone: String(r[1] || ''), opening: num_(r[8]), created: r[10] ? iso_(r[10]) : '' }; });
}
function readAll_() {
  let parties = readParties_(), fixP = false;
  parties.forEach(function (p) { if (!p.id) { p.id = uid_(); fixP = true; } if (!p.created) p.created = iso_(new Date()); });
  const byName = {}, byId = {}; parties.forEach(function (p) { byName[p.name.toLowerCase()] = p; byId[p.id] = p; });
  const s = E_(), n = s.getLastRow();
  const rows = n > 1 ? s.getRange(2, 1, n - 1, NE).getValues() : [];
  let fixE = false; const entries = [];
  rows.forEach(function (r, i) {
    const gave = num_(r[3]), got = num_(r[4]);
    if (!gave && !got && !r[2] && !r[1]) return;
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
  if (fixE) s.getRange(2, 1, rows.length, NE).setValues(rows);
  if (fixP || !hasFormulas_()) writeParties_(parties);
  return { parties: parties, entries: entries };
}

// ---------- Parties tab: balances are live formulas, so saving an entry never rewrites it ----------
function pRow_(p, row) {
  const j = 'J' + row, net = '(I' + row + '+E' + row + '-F' + row + ')';
  return [p.name, p.phone || '', '=ABS' + net, '=IF(' + net + '>0.004,"You\'ll get",IF(' + net + '<-0.004,"You\'ll give","Settled"))',
    '=SUMIFS(Entries!D:D,Entries!F:F,' + j + ')', '=SUMIFS(Entries!E:E,Entries!F:F,' + j + ')', '=COUNTIF(Entries!F:F,' + j + ')',
    '=IF(G' + row + '=0,"",MAXIFS(Entries!A:A,Entries!F:F,' + j + '))', p.opening || 0, p.id, p.created ? date_(p.created) : ''];
}
function hasFormulas_() { const s = P_(); return s.getLastRow() < 2 || String(s.getRange(2, 5).getFormula()).indexOf('SUMIFS') >= 0; }
function writeParties_(parties) {
  parties = parties.slice().sort(function (a, b) { return a.name.localeCompare(b.name); });
  const s = P_(), n = s.getLastRow();
  if (n > 1) s.getRange(2, 1, n - 1, NP).clearContent();
  if (parties.length) s.getRange(2, 1, parties.length, NP).setValues(parties.map(function (p, i) { return pRow_(p, i + 2); }));
  s.getRange('C:C').setNumberFormat('#,##,##0.00'); s.getRange('E:F').setNumberFormat('#,##,##0.00');
  s.getRange('H:H').setNumberFormat('dd-mmm-yyyy'); s.getRange('K:K').setNumberFormat('dd-mmm-yyyy'); s.getRange('J:J').setNumberFormat('@');
  const sm = sheet_('Summary', null);
  sm.clearContents();
  sm.getRange(1, 1, 5, 2).setValues([['HUZEFA KHATABOOK', ''],
    ["You'll get (total)", '=SUMIF(Parties!D:D,"You\'ll get",Parties!C:C)'],
    ["You'll give (total)", '=SUMIF(Parties!D:D,"You\'ll give",Parties!C:C)'],
    ['Parties', '=COUNTA(Parties!J2:J)'], ['Entries', '=COUNTA(Entries!G2:G)']]);
  sm.getRange('B2:B3').setNumberFormat('₹#,##,##0.00'); sm.getRange('A1').setFontWeight('bold').setFontSize(14);
}

// ---------- write ----------
function eRow_(e, pname) {
  return [date_(e.date), pname, e.note || '', e.type === 'gave' ? e.amount : '', e.type === 'got' ? e.amount : '', String(e.pid), String(e.id), String(e.ts == null ? Date.now() : e.ts)];
}
function sortE_(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.ts || 0) - (b.ts || 0); }

function apply_(ops) {
  let parties = null; const pById = {};
  const loadP = function () { if (parties) return; parties = readParties_(); parties.forEach(function (p) { pById[p.id] = p; }); };
  const E = E_(), P = P_();
  const many = ops.filter(function (o) { return o.op === 'entry' || o.op === 'delEntry'; }).length > 10;
  const rowOf = function (id) { if (many || idRow) return ids()[String(id)] || 0; const r = find_(E, 7, id); return r > 0 ? r : 0; };
  let appendE = [], partiesDirty = false, idRow = null, appendIds = {}, bin = [];
  const now = new Date();
  const binRow = function (what, r, p) { // r = Entries row values (or null for a party)
    if (r) return [now, what, r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], '', '', uid_()];
    return [now, what, '', p.name, '', '', '', p.id, '', '', p.phone || '', p.opening || 0, uid_()]; };
  const ids = function () { // entry id -> sheet row, read once per batch
    if (idRow) return idRow; idRow = {}; const n = E.getLastRow();
    if (n > 1) E.getRange(2, 7, n - 1, 1).getValues().forEach(function (r, i) { if (r[0] !== '') idRow[String(r[0])] = i + 2; });
    return idRow; };
  const flush = function () { if (appendE.length) { const start = E.getLastRow() + 1; E.getRange(start, 1, appendE.length, NE).setValues(appendE);
      if (idRow) appendE.forEach(function (r, i) { idRow[r[6]] = start + i; }); appendE = []; appendIds = {}; } };
  ops.forEach(function (o) {
    if (o.op === 'replaceAll') {
      appendE = []; appendIds = {}; idRow = null; parties = [];
      const ps = o.parties.map(function (p) { return { id: p.id, name: p.name, phone: p.phone || '', opening: p.opening || 0, created: p.created || '' }; });
      Object.keys(pById).forEach(function (k) { delete pById[k]; });
      ps.forEach(function (p) { parties.push(p); pById[p.id] = p; });
      const n = E.getLastRow(); if (n > 1) E.getRange(2, 1, n - 1, NE).clearContent();
      const es = o.entries.slice().sort(sortE_);
      if (es.length) E.getRange(2, 1, es.length, NE).setValues(es.map(function (e) { return eRow_(e, (pById[e.pid] || {}).name || ''); }));
      partiesDirty = true;
    } else if (o.op === 'party') {
      loadP(); const p = o.p, old = pById[p.id];
      if (old) {
        const renamed = old.name !== p.name;
        old.name = p.name; old.phone = p.phone || ''; old.opening = p.opening || 0;
        const row = find_(P, 10, p.id);
        if (row > 0 && !renamed) { P.getRange(row, 1, 1, 2).setValues([[old.name, old.phone]]); P.getRange(row, 9).setValue(old.opening); }
        else partiesDirty = true;
        if (renamed) {
          flush(); const n = E.getLastRow();
          if (n > 1) { const v = E.getRange(2, 2, n - 1, 5).getValues(); let ch = false;
            v.forEach(function (r) { if (String(r[4]) === p.id) { r[0] = p.name; ch = true; } });
            if (ch) E.getRange(2, 2, n - 1, 1).setValues(v.map(function (r) { return [r[0]]; })); }
        }
      } else {
        const np = { id: p.id, name: p.name, phone: p.phone || '', opening: p.opening || 0, created: p.created || '' };
        parties.push(np); pById[p.id] = np;
        if (!partiesDirty) { const row = P.getLastRow() + 1; P.getRange(row, 1, 1, NP).setValues([pRow_(np, row)]); }
      }
    } else if (o.op === 'delParty') {
      flush(); loadP();
      const dp = pById[o.id] || { id: o.id, name: '?', phone: '', opening: 0 };
      const i = parties.findIndex(function (p) { return p.id === o.id; }); if (i >= 0) parties.splice(i, 1); delete pById[o.id];
      bin.push(binRow('Party deleted', null, dp));
      idRow = null; const n = E.getLastRow();
      if (n > 1) { const v = E.getRange(2, 1, n - 1, NE).getValues();
        v.forEach(function (r) { if (String(r[5]) === o.id) bin.push(binRow('Deleted with party', r)); });
        const keep = v.filter(function (r) { return String(r[5]) !== o.id; });
        if (keep.length !== v.length) { E.getRange(2, 1, n - 1, NE).clearContent(); if (keep.length) E.getRange(2, 1, keep.length, NE).setValues(keep); } }
      partiesDirty = true;
    } else if (o.op === 'entry') {
      const e = o.e; let pn = o.pn; if (!pn) { loadP(); pn = (pById[e.pid] || {}).name || ''; }
      const row = rowOf(e.id);
      if (row) {
        const rg = E.getRange(row, 1, 1, NE), old = rg.getValues()[0], nw = eRow_(e, pn);
        const same = iso_(old[0]) === e.date && String(old[2]) === String(nw[2]) && num_(old[3]) === num_(nw[3]) && num_(old[4]) === num_(nw[4]) && String(old[5]) === String(nw[5]);
        if (!same) bin.push(binRow('Edited (old version)', old));
        rg.setValues([nw]);
      }
      else if (appendIds[e.id] !== undefined) appendE[appendIds[e.id]] = eRow_(e, pn);
      else { appendIds[e.id] = appendE.length; appendE.push(eRow_(e, pn)); }
    } else if (o.op === 'delEntry') {
      flush(); const row = rowOf(o.id);
      if (row) { bin.push(binRow('Deleted', E.getRange(row, 1, 1, NE).getValues()[0])); E.deleteRow(row); idRow = null; }
    } else if (o.op === 'unbin') { // restore done / delete forever: remove these rows from the Recycle Bin
      const B = B_(), n = B.getLastRow(), del = {}; (o.ids || []).forEach(function (x) { del[x] = 1; });
      if (n > 1) { const v = B.getRange(2, 1, n - 1, NB).getValues(), keep = v.filter(function (r) { return !del[String(r[12])]; });
        if (keep.length !== v.length) { B.getRange(2, 1, n - 1, NB).clearContent(); if (keep.length) B.getRange(2, 1, keep.length, NB).setValues(keep); } }
    }
  });
  flush();
  if (bin.length) { const B = B_(); B.getRange(B.getLastRow() + 1, 1, bin.length, NB).setValues(bin); B.getRange('A:A').setNumberFormat('dd-mmm-yyyy hh:mm'); B.getRange('C:C').setNumberFormat('dd-mmm-yyyy'); }
  if (partiesDirty) { loadP(); writeParties_(parties); }
}
function readBin_() {
  const B = B_(), n = B.getLastRow(); if (n < 2) return [];
  return B.getRange(2, 1, n - 1, NB).getValues().filter(function (r) { return r[12] !== ''; }).map(function (r) {
    const gave = num_(r[5]), got = num_(r[6]);
    return { bid: String(r[12]), at: r[0] instanceof Date ? r[0].getTime() : 0, what: String(r[1]), party: String(r[3]), pid: String(r[7]),
      phone: String(r[10] || ''), opening: num_(r[11]),
      e: r[8] ? { id: String(r[8]), pid: String(r[7]), date: iso_(r[2]), type: gave ? 'gave' : 'got', amount: gave || got, note: String(r[4] || ''), ts: Number(r[9]) || 0 } : null };
  }).reverse();
}

function doGet(e) {
  const q = e.parameter || {};
  if (q.k !== KEY) return out_({ error: 'Wrong key' });
  if (q.bin) return out_({ ok: true, bin: readBin_() });
  const cur = rev_(), since = q.rev === undefined || q.rev === '' ? -1 : Number(q.rev);
  if (since === cur && since > 0) return out_({ ok: true, rev: cur, same: true });
  if (since > 0) { const ops = changesSince_(since); if (ops) return out_({ ok: true, rev: cur, ops: ops }); }
  if (cur === 0) props_().setProperty('REV', '1');
  const d = readAll_();
  return out_({ ok: true, c: 1, rev: rev_(), sheet: ss_().getUrl(),
    parties: d.parties.map(function (p) { return [p.id, p.name, p.phone, p.opening, p.created]; }),
    entries: d.entries.map(function (x) { return [x.id, x.pid, x.date, x.type === 'gave' ? 1 : 0, x.amount, x.note, x.ts]; }) });
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.k !== KEY) return out_({ error: 'Wrong key' });
  const ops = d.ops || [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let rev;
  try {
    apply_(ops);
    const logOps = ops.map(function (o) { const x = JSON.parse(JSON.stringify(o)); delete x.qid; delete x.pn; return x; });
    rev = ops.length ? bump_(logOps, true) : rev_();
  } finally { lock.releaseLock(); }
  return out_({ ok: true, done: ops.map(function (o) { return o.qid; }), rev: rev });
}
