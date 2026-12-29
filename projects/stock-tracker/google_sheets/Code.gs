/**
 * Stock tracker: optional buttons for the Google Sheets version.
 * The sheet works without this script. The script only saves typing: it adds rows to Entries and never changes old rows.
 * Emails go only to the person who turned them on.
 */
var FIRST = 6, LAST = 1505;                       // rows for typing on Entries
var PLAN_FIRST = 7, PLAN_LAST = 20;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Stock tracker')
    .addItem('Record this batch as made (select its row on Plan)', 'recordBatch')
    .addItem('Record this supplier order (from the Order sheet)', 'recordOrder')
    .addSeparator()
    .addItem('Email me today\'s list', 'emailToday')
    .addItem('Turn on the daily 8 am email', 'turnOnDailyEmail')
    .addItem('Turn off the daily email', 'turnOffDailyEmail')
    .addToUi();
}

/** Fills in the date when somebody starts a new row on Entries. */
function onEdit(e) {
  var r = e.range, s = r.getSheet();
  if (s.getName() !== 'Entries' || r.getRow() < FIRST || r.getRow() > LAST || r.getNumRows() > 1) return;
  if (r.getColumn() < 2 || r.getColumn() > 4 || r.getValue() === '') return;
  var day = s.getRange(r.getRow(), 1);
  if (day.getValue() === '') day.setValue(reportDate_());
}

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function reportDate_() { return sheet_('Start').getRange('B5').getValue(); }

/** Adds rows below the last used row of Entries. Each row: date, type, item, quantity, reference, by. */
function addEntries_(rows) {
  var lock = LockService.getDocumentLock(); lock.waitLock(20000);      // two people cannot write to the same row
  try {
    var s = sheet_('Entries'), old = s.getRange(FIRST, 1, LAST - FIRST + 1, 6).getValues(), used = 0;
    old.forEach(function (v, i) { if (v.join('') !== '') used = i + 1; });
    if (used + rows.length > old.length) throw new Error('Entries is full. Copy the formulas further down first.');
    s.getRange(FIRST + used, 1, rows.length, 6).setValues(rows); SpreadsheetApp.flush();
    return FIRST + used;
  } finally { lock.releaseLock(); }
}

function recordBatch() {
  var ui = SpreadsheetApp.getUi(), s = SpreadsheetApp.getActiveSheet(), r = s.getActiveRange().getRow();
  if (s.getName() !== 'Plan' || r < PLAN_FIRST || r > PLAN_LAST) return ui.alert('Select a batch on the Plan sheet first.');
  var v = s.getRange(r, 1, 1, 6).getValues()[0], product = v[1], batch = v[3], left = v[5];
  if (!product || !batch) return ui.alert('This row needs a product and a batch number.');
  var a = ui.prompt('Record ' + batch + ': ' + product, 'How many were made? Still to make: ' + left, ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var text = a.getResponseText().trim(), made = text === '' ? Number(left) : Number(text);
  if (!(made > 0)) return ui.alert('Nothing was recorded. The quantity must be a number above 0.');
  var row = addEntries_([[reportDate_(), 'Make', product, made, batch, 'Menu']]);
  ui.alert('Recorded on Entries row ' + row + '. The ingredients have been taken out of stock.');
}

function recordOrder() {
  var ui = SpreadsheetApp.getUi(), s = sheet_('Order'), supplier = s.getRange('B4').getValue();
  var lines = s.getRange('A9:B28').getValues().filter(function (v) { return v[0] !== '' && v[1] > 0; });
  if (!lines.length) return ui.alert('Nothing to order from ' + supplier + ' today.');
  var a = ui.prompt('Record the order to ' + supplier, lines.length + ' items. Type the order number:', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var no = a.getResponseText().trim();
  if (no === '') return ui.alert('Nothing was recorded. An order number is needed.');
  var taken = sheet_('Entries').getRange(FIRST, 1, LAST - FIRST + 1, 6).getValues().some(function (v) { return v[1] === 'Order' && String(v[4]) === no; });
  if (taken) return ui.alert('Nothing was recorded. Order number ' + no + ' is already on Entries.');
  var day = reportDate_(), row = addEntries_(lines.map(function (v) { return [day, 'Order', v[0], v[1], no, 'Menu']; }));
  ui.alert('Recorded from Entries row ' + row + '. These items now show as on the way.');
}

/** The text of the email, or '' when there is nothing to do. */
function todayText_() {
  var out = [], stock = sheet_('Stock').getRange('A6:O65').getValues();
  var act = stock.filter(function (v) { return ['Order now', 'Make more', 'Below zero'].indexOf(v[11]) >= 0; });
  if (act.length) out.push('TO ORDER OR MAKE', act.map(function (v) { return '- ' + v[0] + ': ' + v[11].toLowerCase() + ', on hand ' + Math.round(v[6] * 10) / 10 + ' ' + v[2] + ', suggested ' + v[12]; }).join('\n'), '');
  var plan = sheet_('Plan').getRange('A7:H20').getValues().filter(function (v) { return v[6] === 'Late' || String(v[7]).indexOf('Short') === 0; });
  if (plan.length) out.push('PLAN', plan.map(function (v) { return '- ' + v[3] + ' ' + v[1] + ': ' + (v[6] === 'Late' ? 'late, ' + v[5] + ' still to make' : 'not enough materials'); }).join('\n'), '');
  var fix = [];
  sheet_('Entries').getRange(FIRST, 1, LAST - FIRST + 1, 8).getValues().forEach(function (v, i) { if (/^(Fix|Check)/.test(v[7])) fix.push('- Row ' + (FIRST + i) + ', ' + (v[2] || 'no item') + ': ' + v[7]); });
  if (fix.length) out.push('ENTRIES TO FIX OR CHECK', fix.join('\n'), '');
  return out.join('\n');
}

function sendToday_() {
  var text = todayText_(); if (text === '') return false;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Stock tracker: what needs attention today', text + '\n' + SpreadsheetApp.getActiveSpreadsheet().getUrl());
  return true;
}
function emailToday() { SpreadsheetApp.getUi().alert(sendToday_() ? 'Sent to your own email address.' : 'Nothing needs attention, so no email was sent.'); }
function dailyEmail() { sendToday_(); }
function removeTriggers_() { ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyEmail') ScriptApp.deleteTrigger(t); }); }
function turnOnDailyEmail() { removeTriggers_(); ScriptApp.newTrigger('dailyEmail').timeBased().everyDays(1).atHour(8).create(); SpreadsheetApp.getUi().alert('On. You will get one email a day, only when something needs attention.'); }
function turnOffDailyEmail() { removeTriggers_(); SpreadsheetApp.getUi().alert('Off.'); }
