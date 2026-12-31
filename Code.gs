/**
 * ISP Stock Management — Google Apps Script backend
 *
 * Attach this script to the ISP Stock Management Google Sheet:
 * Extensions > Apps Script, replace Code.gs with this file, then
 * Deploy > New deployment > Web app
 *   Execute as: Me
 *   Who has access: Anyone
 * Copy the Web app URL and set it as SCRIPT_URL in index.html.
 *
 * The software POSTs each entry here; this script appends it to the
 * Entries tab and rebuilds Dashboard, Stock Summary, Daily Summary,
 * Monthly Summary and the chart data tabs from Entries. A POST with
 * {type:'delete', entryId} removes that Entries row (Undo/Delete in
 * the software) and rebuilds the same tabs.
 */

var PIN_HASH = 'be7007310e1c7d57a243ce6c96322a9bf3ec3a3056b284d4fd837bed93a6dca8';

var SPREADSHEET_ID = '1i7RjbW9IW7QptKWgm-9aXIqellr3tTYY6_agMGb4T98';

var ITEMS = [
  { name: 'Chargers', unit: 'pcs' },
  { name: 'Fiber Patch Cords', unit: 'packets' },
  { name: 'Fiber Sleeves', unit: 'packets' },
  { name: 'Fiber Wire', unit: 'meters' },
  { name: 'WiFi Routers', unit: 'pcs' }
];

function ss_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function sheet_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) sh = ss_().insertSheet(name);
  return sh;
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function fmtDate_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v || '').slice(0, 10);
}

/** Read all rows from Entries, normalised. */
function readEntries_() {
  var sh = sheet_('Entries');
  var values = sh.getDataRange().getValues();
  var entries = [];
  var closedDays = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (!row[0] && !row[1] && !row[2]) continue;
    var date = fmtDate_(row[0]);
    var item = String(row[1] || '');
    var type = String(row[2] || '');
    var qty = Number(row[3]) || 0;
    var unit = String(row[4] || '');
    var id = String(row[5] || '');
    if (/close/i.test(type)) {
      if (date && closedDays.indexOf(date) === -1) closedDays.push(date);
      continue;
    }
    var kind = /receiv/i.test(type) ? 'received' : 'used';
    entries.push({
      date: date,
      item: item,
      type: kind,
      qty: Math.abs(qty),
      unit: unit,
      id: id,
      entryId: id
    });
  }
  return { entries: entries, closedDays: closedDays };
}

function pinOk_(pin) {
  if (!pin) return false;
  var digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(pin), Utilities.Charset.UTF_8);
  var hex = digest.map(function (b) {
    var v = (b + 256) % 256;
    return (v < 16 ? '0' : '') + v.toString(16);
  }).join('');
  return hex === PIN_HASH;
}

function doGet(e) {
  if (!pinOk_(e && e.parameter && e.parameter.pin)) {
    return json_({ ok: false, error: 'Invalid PIN' });
  }
  var data = readEntries_();
  return json_({ ok: true, entries: data.entries, closedDays: data.closedDays });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var body = {};
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
    var type = String(body.type || '');
    if (!pinOk_(body.pin)) {
      return json_({ ok: false, error: 'Invalid PIN' });
    }

    if (type === 'delete') {
      var entryId = String(body.entryId || body.id || '');
      if (!entryId) return json_({ ok: false, error: 'Missing entryId.' });
      var entriesSheet = sheet_('Entries');
      var values = entriesSheet.getDataRange().getValues();
      for (var r = 1; r < values.length; r++) {
        if (String(values[r][5] || '') === entryId) {
          entriesSheet.deleteRow(r + 1);
          rebuildAll_();
          return json_({ ok: true, deleted: entryId });
        }
      }
      return json_({ ok: false, error: 'Entry not found.' });
    }

    var date = String(body.date || '').slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
      return json_({ ok: false, error: 'Invalid date.' });
    }

    var sh = sheet_('Entries');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Date', 'Item', 'Type', 'Quantity (+/-)', 'Unit', 'Entry ID']);
    }

    if (type === 'close') {
      var existing = readEntries_().closedDays;
      if (existing.indexOf(date) === -1) {
        sh.appendRow([date, '', 'Day Close', 0, '', 'close-' + date]);
      }
      rebuildAll_();
      return json_({ ok: true });
    }

    if (type !== 'received' && type !== 'used') {
      return json_({ ok: false, error: 'Invalid type.' });
    }
    var item = null;
    for (var i = 0; i < ITEMS.length; i++) {
      if (ITEMS[i].name === body.item) item = ITEMS[i];
    }
    if (!item) return json_({ ok: false, error: 'Unknown item.' });

    var qty = Number(body.qty);
    if (!(qty > 0)) return json_({ ok: false, error: 'Invalid quantity.' });

    if (type === 'used') {
      var available = totals_(readEntries_().entries)[item.name].available;
      if (qty > available) {
        return json_({ ok: false, error: 'Not enough available stock.' });
      }
    }

    sh.appendRow([
      date,
      item.name,
      type === 'received' ? 'Stock Received' : 'Used Today',
      type === 'received' ? qty : -qty,
      item.unit,
      String(body.id || ('entry-' + Date.now()))
    ]);
    rebuildAll_();
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function totals_(entries) {
  var t = {};
  ITEMS.forEach(function (it) {
    t[it.name] = { received: 0, used: 0, available: 0, lastReceived: '' };
  });
  entries.forEach(function (en) {
    if (!t[en.item]) return;
    if (en.type === 'received') {
      t[en.item].received += en.qty;
      if (en.date > t[en.item].lastReceived) t[en.item].lastReceived = en.date;
    } else {
      t[en.item].used += en.qty;
    }
  });
  ITEMS.forEach(function (it) {
    t[it.name].available = t[it.name].received - t[it.name].used;
  });
  return t;
}

function writeRows_(sh, startRow, rows, width) {
  var last = sh.getLastRow();
  if (last >= startRow) {
    sh.getRange(startRow, 1, last - startRow + 1, width).clearContent();
  }
  if (rows.length) {
    sh.getRange(startRow, 1, rows.length, width).setValues(rows);
  }
}

/** Rebuild every summary tab from Entries. Safe to run manually. */
function rebuildAll() {
  rebuildAll_();
}

function rebuildAll_() {
  var data = readEntries_();
  var entries = data.entries.slice().sort(function (a, b) {
    return a.date < b.date ? -1 : a.date > b.date ? 1 : 0;
  });
  var totals = totals_(entries);

  // Dashboard: title rows 1-2, header row 3, item rows 4-8.
  var dash = sheet_('Dashboard');
  var dashRows = ITEMS.map(function (it) {
    var t = totals[it.name];
    return [it.name, it.unit, t.available, t.received, t.used, t.lastReceived];
  });
  dash.getRange(4, 1, dashRows.length, 6).setValues(dashRows);

  // Stock Summary: keep Category/prices, update totals columns D-F and J.
  var summary = sheet_('Stock Summary');
  var sumValues = summary.getDataRange().getValues();
  ITEMS.forEach(function (it) {
    var t = totals[it.name];
    var found = -1;
    for (var r = 1; r < sumValues.length; r++) {
      if (String(sumValues[r][0]) === it.name) { found = r + 1; break; }
    }
    if (found === -1) {
      summary.appendRow([it.name, 'ISP Equipment', it.unit, t.available,
        t.received, t.used, 0, 0, 0, t.lastReceived]);
    } else {
      summary.getRange(found, 4, 1, 3)
        .setValues([[t.available, t.received, t.used]]);
      summary.getRange(found, 10).setValue(t.lastReceived);
    }
  });

  // Daily Summary: one row per date x item.
  var datesMap = {};
  entries.forEach(function (en) { datesMap[en.date] = true; });
  data.closedDays.forEach(function (d) { datesMap[d] = true; });
  var dates = Object.keys(datesMap).sort();
  var dailyRows = [];
  dates.forEach(function (date) {
    ITEMS.forEach(function (it) {
      var opening = 0, received = 0, used = 0;
      entries.forEach(function (en) {
        if (en.item !== it.name) return;
        var signed = en.type === 'received' ? en.qty : -en.qty;
        if (en.date < date) opening += signed;
        else if (en.date === date) {
          if (en.type === 'received') received += en.qty; else used += en.qty;
        }
      });
      dailyRows.push([
        date, it.name, it.unit, opening, received, used,
        opening + received - used,
        data.closedDays.indexOf(date) !== -1 ? 'Closed' : 'Open'
      ]);
    });
  });
  writeRows_(sheet_('Daily Summary'), 2, dailyRows, 8);

  // Monthly Summary: one row per month x item.
  var monthsMap = {};
  entries.forEach(function (en) { monthsMap[en.date.slice(0, 7)] = true; });
  var months = Object.keys(monthsMap).sort();
  var monthlyRows = [];
  months.forEach(function (month) {
    ITEMS.forEach(function (it) {
      var opening = 0, received = 0, used = 0, receipts = 0;
      var receiptDates = [], lastReceived = '';
      entries.forEach(function (en) {
        if (en.item !== it.name) return;
        var m = en.date.slice(0, 7);
        var signed = en.type === 'received' ? en.qty : -en.qty;
        if (m < month) opening += signed;
        else if (m === month) {
          if (en.type === 'received') {
            received += en.qty;
            receipts++;
            if (receiptDates.indexOf(en.date) === -1) receiptDates.push(en.date);
            if (en.date > lastReceived) lastReceived = en.date;
          } else {
            used += en.qty;
          }
        }
      });
      monthlyRows.push([
        month, it.name, it.unit, opening, received, receipts,
        receiptDates.join(', '), used, opening + received - used, lastReceived
      ]);
    });
  });
  writeRows_(sheet_('Monthly Summary'), 2, monthlyRows, 10);

  // Chart Data Daily: Date + used per item (alphabetical item order).
  var chartDailyRows = dates.map(function (date) {
    var row = [date];
    ITEMS.forEach(function (it) {
      var used = 0;
      entries.forEach(function (en) {
        if (en.item === it.name && en.date === date && en.type === 'used') {
          used += en.qty;
        }
      });
      row.push(used);
    });
    return row;
  });
  if (chartDailyRows.length) {
    writeRows_(sheet_('Chart Data Daily'), 2, chartDailyRows, 6);
  }

  // Chart Data Monthly: Month + received/used pair per item.
  var chartMonthlyRows = months.map(function (month) {
    var row = [month];
    ITEMS.forEach(function (it) {
      var received = 0, used = 0;
      entries.forEach(function (en) {
        if (en.item !== it.name || en.date.slice(0, 7) !== month) return;
        if (en.type === 'received') received += en.qty; else used += en.qty;
      });
      row.push(received, used);
    });
    return row;
  });
  if (chartMonthlyRows.length) {
    writeRows_(sheet_('Chart Data Monthly'), 2, chartMonthlyRows, 11);
  }
}
