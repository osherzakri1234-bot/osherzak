// Runs server/Code.gs against in-memory mocks of Apps Script services.
const fs = require('fs'), vm = require('vm');
const src = fs.readFileSync(process.argv[2], 'utf8');

function makeSheet(name) {
  const rows = []; // rows[r][c], 0-based
  const cell = (r, c) => { while (rows.length <= r) rows.push([]); return rows[r][c] === undefined ? '' : rows[r][c]; };
  const sh = {
    name, rows,
    getLastRow: () => { let n = rows.length; while (n && rows[n - 1].every(v => v === '' || v === undefined)) n--; return n; },
    getMaxColumns: () => 26, getMaxRows: () => 1000,
    insertColumnsAfter() {}, setFrozenRows() {}, setRightToLeft() {}, setColumnWidth() {},
    appendRow(vals) { rows.push(vals.slice()); },
    deleteRow(r) { rows.splice(r - 1, 1); },
    getRange(r, c, nr, nc) {
      if (typeof r === 'string') return { setNumberFormat() { return this; } };
      nr = nr || 1; nc = nc || 1;
      const rg = {
        getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => cell(r - 1 + i, c - 1 + j))),
        setValues(v) { v.forEach((row, i) => row.forEach((x, j) => { cell(r - 1 + i, 0); rows[r - 1 + i][c - 1 + j] = x; })); return rg; },
        setValue(x) { cell(r - 1, 0); rows[r - 1][c - 1] = x; return rg; },
        clearContent() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { cell(r - 1 + i, 0); rows[r - 1 + i][c - 1 + j] = ''; } return rg; },
        setNumberFormat() { return rg; }, setFontWeight() { return rg; }, setBackground() { return rg; }, setFontColor() { return rg; }, setDataValidation() { return rg; }
      };
      return rg;
    }
  };
  return sh;
}
const sheets = {};
const ss = { getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = makeSheet(n)), getSheets: () => Object.values(sheets), setSpreadsheetTimeZone() {}, deleteSheet() {}, getId: () => 'X' };
const store = () => { const m = {}; return { getProperty: k => (k in m ? m[k] : null), setProperty: (k, v) => { m[k] = String(v); }, deleteProperty: k => { delete m[k]; }, get: k => (k in m ? m[k] : null), put: (k, v) => { m[k] = String(v); }, remove: k => { delete m[k]; } }; };
const props = store(), cache = store();
const mails = [];
const fmt = (d, tz, f) => {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', { timeZone: 'Asia/Jerusalem', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false, weekday: 'short' }).formatToParts(d).map(x => [x.type, x.value]));
  const u = { Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7 }[p.weekday];
  return f.replace('yyyy', p.year).replace('yy', p.year.slice(2)).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour === '24' ? '00' : p.hour).replace('mm', p.minute).replace('ss', p.second).replace(/^u$/, String(u)).replace(/^H$/, String(+p.hour)).replace(/^m$/, String(+p.minute));
};
const ctx = {
  console, JSON, Math, Date, Number, String, Object, Array, RegExp, Error, encodeURIComponent,
  SpreadsheetApp: { getActive: () => ss, openById: () => ss, newDataValidation: () => ({ requireValueInList() { return this; }, setAllowInvalid() { return this; }, build() { return {}; } }) },
  PropertiesService: { getScriptProperties: () => props },
  CacheService: { getScriptCache: () => cache },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  MailApp: { sendEmail: m => mails.push(m), getRemainingDailyQuota: () => 100 },
  UrlFetchApp: { fetch: () => ({ getResponseCode: () => 200, getContentText: () => '{}' }) },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'me@x' }) },
  ScriptApp: { getProjectTriggers: () => [], deleteTrigger() {}, newTrigger: () => ({ timeBased() { return this; }, everyDays() { return this; }, everyHours() { return this; }, everyMinutes() { return this; }, atHour() { return this; }, inTimezone() { return this; }, create() {} }), getService: () => ({ getUrl: () => 'https://x' }) },
  HtmlService: {}, ContentService: { createTextOutput: t => ({ setMimeType: () => t }), MimeType: { JSON: 1 } },
  Logger: { log() {} },
  Utilities: { formatDate: fmt, getUuid: () => Math.random().toString(16).slice(2) + Math.random().toString(16).slice(2), sleep() {},
    base64Encode: s => Buffer.from(String(s)).toString('base64'), base64EncodeWebSafe: s => Buffer.from(typeof s === 'string' ? s : Buffer.from(s)).toString('base64url'),
    computeDigest: (a, s) => [...require('crypto').createHash('md5').update(String(s)).digest()], computeHmacSha256Signature: (s, k) => [...require('crypto').createHmac('sha256', k).update(s).digest()],
    DigestAlgorithm: { MD5: 1, SHA_256: 2 }, Charset: { UTF_8: 1 } }
};
vm.createContext(ctx);
vm.runInContext(src + '\n;this.__api={setup,api,doPost,bridge_,readTable_,updateRow_,appendRows_,setSetting_,health_,savePing_,morningPlanCheck,wrapEmail_,upgradeColumns,SH,now_};', ctx);
const G = ctx.__api;
let fails = 0; const ok = (c, m) => { console.log((c ? 'PASS ' : 'FAIL ') + m); if (!c) fails++; };

G.setup();
G.setSetting_('קוד סוכן', '482913'); G.setSetting_('קוד בעלים', '771204'); G.setSetting_('פריוריטי - פעיל', 'כן');
props.setProperty('BRIDGE_KEY', 'k');
const call = (action, data, pin) => G.api({ pin: pin || '482913', action, data });

// T020 checkIn idempotent
const c1 = call('checkIn', { custId: 'DEMO1', custName: 'לקוח 1', reqId: 'R1' });
const c2 = call('checkIn', { custId: 'DEMO1', custName: 'לקוח 1', reqId: 'R1' });
ok(c1.ok && c2.data['מזהה'] === c1.data['מזהה'] && G.readTable_(G.SH.VISITS).length === 1, 'checkIn with same reqId returns the same visit');
// finishVisit idempotent
const ord = { lines: [{ sku: 'DEMO-100-M', qty: 2, price: 10 }], notes: '' };
const f1 = call('finishVisit', { visitId: c1.data['מזהה'], order: ord });
const f2 = call('finishVisit', { visitId: c1.data['מזהה'], order: ord });
ok(f1.ok && f2.ok && f2.data.duplicate === true, 'second finishVisit is a duplicate');
ok(G.readTable_(G.SH.ORDERS).length === 1, 'only one order created (' + G.readTable_(G.SH.ORDERS).length + ')');
ok(f2.data.order && f2.data.order['מזהה'] === f1.data.order['מזהה'], 'duplicate returns the original order');
// addCustomer idempotent
call('addCustomer', { id: 'NEWR9', name: 'חנות חדשה' }); call('addCustomer', { id: 'NEWR9', name: 'חנות חדשה' });
ok(G.readTable_(G.SH.CUSTOMERS).filter(c => c['מזהה'] === 'NEWR9').length === 1, 'addCustomer with same id creates one row');

// T024 order for new customer waits, then links when opened
const v2 = call('checkIn', { custId: 'NEWR9', custName: 'חנות חדשה', reqId: 'R2' });
call('finishVisit', { visitId: v2.data['מזהה'], order: ord });
let p = G.bridge_({ key: 'k', action: 'bridgePending' });
const o2 = G.readTable_(G.SH.ORDERS).find(o => o['מזהה לקוח'] === 'NEWR9');
ok(p.data.length === 1 && o2['סטטוס פריוריטי'] === 'ממתין לפתיחת לקוח', 'new-customer order waits (not failed): ' + o2['סטטוס פריוריטי']);
G.appendRows_(G.SH.CUSTOMERS, [{ 'מזהה': '50123', 'שם': 'חנות חדשה', 'סטטוס': 'קבוע' }]);
p = G.bridge_({ key: 'k', action: 'bridgePending' });
const o2b = G.readTable_(G.SH.ORDERS).find(o => o['מזהה'] === o2['מזהה']);
ok(p.data.length === 1 && p.data[0].body.CUSTNAME === '50123' && o2b['מזהה לקוח'] === '50123', 'order linked to opened customer and sent');

// T021 stuck in sending > 30 min -> failed, needs check
const orders = G.readTable_(G.SH.ORDERS); const si = orders.findIndex(o => o['סטטוס פריוריטי'] === 'בשליחה');
G.updateRow_(G.SH.ORDERS, si, { 'נשלח לגשר': '2020-01-01 10:00' });
p = G.bridge_({ key: 'k', action: 'bridgePending' });
const st = G.readTable_(G.SH.ORDERS)[si];
ok(st['סטטוס פריוריטי'] === 'נכשל' && /לבדוק בפריוריטי/.test(st['שגיאה']) && !p.data.some(x => x.orderId === st['מזהה']), 'stuck order flagged for manual check, not resent');

// reference field only when configured
G.setSetting_('פריוריטי - שדה אסמכתא', 'REFERENCE');
const v3 = call('checkIn', { custId: 'DEMO2', custName: 'לקוח 2', reqId: 'R3' }); call('finishVisit', { visitId: v3.data['מזהה'], order: ord });
p = G.bridge_({ key: 'k', action: 'bridgePending' });
ok(p.data.length && /^O/.test(p.data[p.data.length - 1].body.REFERENCE), 'order id sent in configured reference field');

// T022 PIN lockout
for (let i = 0; i < 30; i++) G.api({ pin: '0000' + i, action: 'login' });
const locked = G.api({ pin: '482913', action: 'login' });
ok(!locked.ok && /יותר מדי/.test(locked.error), 'PIN locked after 30 wrong codes');
ok(mails.some(m => /אבטחה|נעילת כניסה/.test(m.subject + m.htmlBody)), 'lockout alert e-mailed');
cache.remove('pin_fails');

// health flags
G.setSetting_('קוד סוכן', '1234');
const h = G.health_();
ok(h.defaultCodes === true && 'waitingNewCustomer' in h, 'health reports default codes');
G.setSetting_('קוד סוכן', '482913');

// dashboard + bootstrap still work with read cache
const d = call('dashboard', {}, '771204'); const b = call('bootstrap', {});
ok(d.ok && d.data.health && b.ok && b.data.customers.length >= 3, 'dashboard and bootstrap work with read cache');

// measuredAt on pings
const ago = new Date(Date.now() - 45 * 60000);
const r = G.savePing_({ lat: '32.1', lng: '34.8', status: 'ok', measuredAt: fmt(ago, '', 'yyyy-MM-dd HH:mm') });
ok(r['זמן'] === fmt(ago, '', 'yyyy-MM-dd HH:mm'), 'late ping keeps measured time');
ok(/#952f33/.test(G.wrapEmail_('t', 'x')) && !/#f5a300/.test(G.wrapEmail_('t', 'x')), 'emails use CARGO colors');
G.upgradeColumns();
ok(G.readTable_(G.SH.VISITS)[0]['מזהה בקשה'] === 'R1', 'visits keep request id column');
console.log(fails ? 'RESULT FAILED ' + fails : 'RESULT OK');
