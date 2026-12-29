// Tests the logic of Code.gs with a small stand-in for Google Sheets. It does not replace a test in real Google Sheets.
// Usage: node test_code.js <sheets.json>     (sheets.json: the values of Stock_Tracker.xlsx, written by export_values.py)
const fs = require('fs'), path = require('path'), vm = require('vm');
const data = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
let passed = 0, failed = 0;
const ok = (name, cond) => { cond ? passed++ : failed++; if (!cond) console.log('  FAILED: ' + name); };
const copy = x => JSON.parse(JSON.stringify(x));

function world() {
  const cells = copy(data), log = { alerts: [], mails: [], triggers: [], menu: [], locks: 0 }, w = { log, cells, answer: '', button: 'OK', active: 'Home', row: 1 };
  const colNo = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const sheet = name => ({
    getName: () => name,
    getRange(a, b, c = 1, d = 1) {
      if (typeof a === 'string') { const m = a.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/); const r2 = m[4] || m[2], c2 = m[3] || m[1]; [a, b, c, d] = [+m[2], colNo(m[1]), r2 - m[2] + 1, colNo(c2) - colNo(m[1]) + 1]; }
      const g = cells[name], get = (r, k) => { while (g.length < r) g.push([]); const v = g[r - 1][k - 1]; return v === undefined || v === null ? '' : v; };
      return {
        getValue: () => get(a, b), setValue: v => { get(a, b); g[a - 1][b - 1] = v; }, getRow: () => a, getColumn: () => b, getNumRows: () => c, getSheet: () => sheet(name),
        getValues: () => Array.from({ length: c }, (_, i) => Array.from({ length: d }, (_, j) => get(a + i, b + j))),
        setValues: v => { if (v.length !== c || v.some(x => x.length !== d)) throw new Error('size does not match'); v.forEach((x, i) => x.forEach((y, j) => { get(a + i, b + j); g[a + i - 1][b + j - 1] = y; })); }
      };
    },
    getActiveRange: () => ({ getRow: () => w.row })
  });
  const menu = { addItem: (t, f) => (log.menu.push(f), menu), addSeparator: () => menu, addToUi() {} };
  const ui = { Button: { OK: 'OK' }, ButtonSet: { OK_CANCEL: 1 }, alert: t => { log.alerts.push(t); }, prompt: () => ({ getSelectedButton: () => w.button, getResponseText: () => w.answer }), createMenu: () => menu };
  w.sheet = sheet;
  w.ctx = vm.createContext({
    SpreadsheetApp: { getUi: () => ui, getActiveSpreadsheet: () => ({ getSheetByName: sheet, getUrl: () => 'LINK' }), getActiveSheet: () => sheet(w.active), flush() {} },
    LockService: { getDocumentLock: () => ({ waitLock: () => log.locks++, releaseLock: () => log.locks-- }) },
    MailApp: { sendEmail: (to, s, b) => log.mails.push({ to, s, b }) }, Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) },
    ScriptApp: { getProjectTriggers: () => log.triggers.slice(), deleteTrigger: t => log.triggers.splice(log.triggers.indexOf(t), 1), newTrigger: f => ({ timeBased() { return this; }, everyDays() { return this; }, atHour() { return this; }, create: () => log.triggers.push({ getHandlerFunction: () => f }) }) }
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8'), w.ctx);
  w.typed = () => cells.Entries.slice(5).filter(r => r.slice(0, 6).some(v => v !== null && v !== '' && v !== undefined));
  return w;
}
const base = world().typed().length, next = 5 + base;      // position of the first empty row
let w = world(); w.ctx.onOpen(); ok('every menu item has a function', w.log.menu.length === 5 && w.log.menu.every(f => typeof w.ctx[f] === 'function'));

w = world(); w.active = 'Plan'; w.row = 10; w.answer = ''; w.ctx.recordBatch(); let r = w.cells.Entries[next];
ok('batch: one row added', w.typed().length === base + 1); ok('batch: right values', r[1] === 'Make' && r[2] === 'Red Pepper Relish' && r[3] === 96 && r[4] === 'W51-4' && r[0] === w.cells.Start[4][1]);
ok('batch: grey columns untouched', w.cells.Entries[next][7] === data.Entries[next][7]); ok('batch: lock released', w.log.locks === 0);
w = world(); w.active = 'Plan'; w.row = 10; w.answer = '90'; w.ctx.recordBatch(); ok('batch: typed quantity is used', w.cells.Entries[next][3] === 90);
for (const bad of ['0', '-5', 'ten']) { w = world(); w.active = 'Plan'; w.row = 10; w.answer = bad; w.ctx.recordBatch(); ok('batch: refuses ' + bad, w.typed().length === base); }
w = world(); w.active = 'Plan'; w.row = 7; w.ctx.recordBatch(); ok('batch: a finished batch is not recorded twice', w.typed().length === base);
w = world(); w.active = 'Plan'; w.row = 18; w.ctx.recordBatch(); ok('batch: refuses an empty row', w.typed().length === base);
w = world(); w.active = 'Home'; w.row = 10; w.ctx.recordBatch(); ok('batch: refuses another sheet', w.typed().length === base);
w = world(); w.active = 'Plan'; w.row = 10; w.button = 'CANCEL'; w.ctx.recordBatch(); ok('batch: cancel does nothing', w.typed().length === base);

w = world(); w.answer = 'PO-900'; w.ctx.recordOrder(); r = w.cells.Entries.slice(next, next + 3);
ok('order: three rows added', w.typed().length === base + 3); ok('order: right values', r.map(x => x[2] + x[3]).join() === 'Onions90,Apples90,Chillies16' && r.every(x => x[1] === 'Order' && x[4] === 'PO-900'));
w.ctx.recordOrder(); ok('order: same number refused', w.typed().length === base + 3);
w = world(); w.answer = ' '; w.ctx.recordOrder(); ok('order: number needed', w.typed().length === base);
w = world(); w.cells.Order.forEach((x, i) => { if (i >= 8 && i < 28) x[0] = x[1] = ''; }); w.answer = 'PO-901'; w.ctx.recordOrder(); ok('order: nothing to order', w.typed().length === base);

w = world(); w.cells.Entries[next][2] = 'Sugar'; w.ctx.onEdit({ range: w.sheet('Entries').getRange(next + 1, 3) }); ok('date filled in', w.cells.Entries[next][0] === w.cells.Start[4][1]);
w = world(); const d = w.cells.Entries[10][0]; w.ctx.onEdit({ range: w.sheet('Entries').getRange(11, 3) }); ok('existing date kept', w.cells.Entries[10][0] === d);
w = world(); w.ctx.onEdit({ range: w.sheet('Items').getRange(11, 3) }); ok('other sheets ignored', JSON.stringify(w.cells) === JSON.stringify(data));

w = world(); w.ctx.emailToday(); const m = w.log.mails[0];
ok('email goes to the owner only', w.log.mails.length === 1 && m.to === 'owner@example.com'); ok('email lists orders', ['Onions', 'Apples', 'Chillies', 'Mustard Seed', 'Bottle 250 ml'].every(x => m.b.includes('- ' + x + ': order now')));
ok('email lists the plan', m.b.includes('W51-3 Smoky Tomato Sauce: late, 24') && m.b.includes('W51-7') && m.b.includes('W51-8') && !m.b.includes('W51-5')); ok('email lists mistakes', (m.b.match(/- Row \d+/g) || []).length === 5 && m.b.includes('Row 245, Suger'));
w = world(); w.cells.Stock.forEach((x, i) => { if (i > 4) x[11] = 'OK'; }); w.cells.Plan.forEach(x => { x[6] = 'Done'; x[7] = ''; }); w.cells.Entries.forEach((x, i) => { if (i > 4) x[7] = 'OK'; }); w.ctx.dailyEmail(); ok('no email when nothing is wrong', w.log.mails.length === 0);
w = world(); w.ctx.turnOnDailyEmail(); w.ctx.turnOnDailyEmail(); ok('only one daily email', w.log.triggers.length === 1); w.ctx.turnOffDailyEmail(); ok('daily email off', w.log.triggers.length === 0);
w = world(); while (w.typed().length < 1500) w.cells.Entries[5 + w.typed().length] = ['x', 'x', 'x', 1, 'x', 'x']; let full = ''; try { w.ctx.addEntries_([[1, 1, 1, 1, 1, 1]]); } catch (e) { full = e.message; } ok('a full sheet stops with a message', full.includes('full') && w.log.locks === 0);
console.log(`${passed} of ${passed + failed} script tests passed`); process.exit(failed ? 1 : 0);
