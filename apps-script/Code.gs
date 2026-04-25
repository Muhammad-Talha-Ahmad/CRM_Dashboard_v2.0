/**
 * ZMT Business Dashboard Google Apps Script bridge
 *
 * Setup:
 * 1) Google Sheet open karo.
 * 2) Extensions > Apps Script.
 * 3) Is file ka sara code Code.gs me paste karo.
 * 4) Project Settings > Script properties:
 *    APP_TOKEN = any long random secret token
 *    Optional SPREADSHEET_ID = your Google Sheet ID, only needed if script is standalone
 * 5) Deploy > New deployment > Web app.
 *    Execute as: Me
 *    Who has access: Anyone
 * 6) Deployment /exec URL and APP_TOKEN React .env me paste karo.
 */

const TABLE_HEADERS = {
  clients: ['id', 'name', 'phone', 'email', 'address', 'city', 'source', 'tags', 'status', 'notes', 'createdAt', 'updatedAt'],
  products: ['id', 'name', 'sku', 'category', 'salePrice', 'costPrice', 'durationDays', 'stockQty', 'lowStockAt', 'active', 'notes', 'createdAt', 'updatedAt'],
  orders: ['id', 'clientId', 'productId', 'productName', 'quantity', 'deliveryDate', 'expiryDate', 'totalAmount', 'costAmount', 'paidAmount', 'remainingAmount', 'paymentStatus', 'orderStatus', 'priority', 'source', 'notes', 'createdAt', 'updatedAt'],
  payments: ['id', 'orderId', 'clientId', 'amount', 'method', 'paymentDate', 'notes', 'createdAt'],
  expenses: ['id', 'title', 'category', 'vendor', 'paymentMethod', 'amount', 'expenseDate', 'notes', 'createdAt', 'updatedAt'],
  followups: ['id', 'clientId', 'orderId', 'type', 'priority', 'dueDate', 'status', 'notes', 'result', 'createdAt', 'updatedAt', 'completedAt'],
};

function doGet(e) {
  try {
    const params = e && e.parameter ? e.parameter : {};
    authorize_(params.token);
    const action = params.action || 'read';

    if (action === 'setup') {
      setupSheets_();
      return output_({ ok: true, message: 'Sheets setup complete' }, params.callback);
    }

    if (action === 'read') {
      setupSheets_();
      return output_({ ok: true, data: readAll_() }, params.callback);
    }

    return output_({ ok: false, error: 'Unknown GET action: ' + action }, params.callback);
  } catch (error) {
    return output_({ ok: false, error: String(error.message || error) }, e && e.parameter && e.parameter.callback);
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    authorize_(payload.token);
    const action = payload.action;
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);

    try {
      setupSheets_();

      if (action === 'setup') {
        return output_({ ok: true, message: 'Sheets setup complete' });
      }

      if (action === 'upsert') {
        validateTable_(payload.table);
        upsert_(payload.table, payload.record || {});
        return output_({ ok: true, message: 'Saved' });
      }

      if (action === 'delete') {
        validateTable_(payload.table);
        deleteById_(payload.table, payload.id);
        return output_({ ok: true, message: 'Deleted' });
      }

      if (action === 'replaceAll') {
        replaceAll_(payload.data || {});
        return output_({ ok: true, message: 'All data replaced' });
      }

      return output_({ ok: false, error: 'Unknown POST action: ' + action });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return output_({ ok: false, error: String(error.message || error) });
  }
}

function authorize_(token) {
  const expected = PropertiesService.getScriptProperties().getProperty('APP_TOKEN');
  if (!expected) throw new Error('APP_TOKEN script property is missing. Add it in Apps Script Project Settings.');
  if (!token || token !== expected) throw new Error('Unauthorized: token is missing or incorrect.');
}

function getSpreadsheet_() {
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (spreadsheetId) return SpreadsheetApp.openById(spreadsheetId);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('No spreadsheet found. Bind this script to a Google Sheet or set SPREADSHEET_ID.');
}

function setupSheets_() {
  Object.keys(TABLE_HEADERS).forEach(function(table) {
    ensureSheet_(table);
  });
}

function ensureSheet_(table) {
  validateTable_(table);
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(table);
  if (!sheet) sheet = ss.insertSheet(table);

  const desired = TABLE_HEADERS[table];
  const current = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), desired.length)).getDisplayValues()[0] : [];

  if (current.join('|') !== desired.join('|')) {
    migrateHeaders_(sheet, current, desired);
  }

  sheet.getRange(1, 1, 1, desired.length).setValues([desired]);
  sheet.setFrozenRows(1);
  try {
    sheet.getRange(1, 1, 1, desired.length).setFontWeight('bold').setBackground('#eef4ff');
    sheet.autoResizeColumns(1, desired.length);
  } catch (error) {
    // Formatting is optional.
  }
  return sheet;
}

function migrateHeaders_(sheet, oldHeaders, newHeaders) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !oldHeaders || !oldHeaders.filter(String).length) {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders]);
    return;
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), oldHeaders.length)).getValues();
  const migrated = rows.map(function(row) {
    return newHeaders.map(function(header) {
      const oldIndex = oldHeaders.indexOf(header);
      return oldIndex >= 0 ? row[oldIndex] : '';
    });
  });

  sheet.clearContents();
  sheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders]);
  if (migrated.length) sheet.getRange(2, 1, migrated.length, newHeaders.length).setValues(migrated);
}

function validateTable_(table) {
  if (!TABLE_HEADERS[table]) throw new Error('Invalid table: ' + table);
}

function readAll_() {
  const result = {};
  Object.keys(TABLE_HEADERS).forEach(function(table) {
    result[table] = readTable_(table);
  });
  return result;
}

function readTable_(table) {
  const sheet = ensureSheet_(table);
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length <= 1) return [];
  const headers = TABLE_HEADERS[table];

  return values.slice(1).map(function(row) {
    const item = {};
    headers.forEach(function(header, index) {
      item[header] = row[index] || '';
    });
    return item;
  }).filter(function(item) {
    return item.id;
  });
}

function upsert_(table, record) {
  if (!record || !record.id) throw new Error('Record must have an id.');
  const sheet = ensureSheet_(table);
  const headers = TABLE_HEADERS[table];
  const row = headers.map(function(header) { return cleanCell_(record[header]); });
  const lastRow = sheet.getLastRow();
  let targetRow = -1;

  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().map(function(r) { return r[0]; });
    const index = ids.indexOf(String(record.id));
    if (index >= 0) targetRow = index + 2;
  }

  if (targetRow > -1) sheet.getRange(targetRow, 1, 1, headers.length).setValues([row]);
  else sheet.appendRow(row);
}

function deleteById_(table, id) {
  if (!id) throw new Error('Missing id for delete.');
  const sheet = ensureSheet_(table);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().map(function(r) { return r[0]; });
  const index = ids.indexOf(String(id));
  if (index >= 0) sheet.deleteRow(index + 2);
}

function replaceAll_(data) {
  Object.keys(TABLE_HEADERS).forEach(function(table) {
    const sheet = ensureSheet_(table);
    const headers = TABLE_HEADERS[table];
    const rows = Array.isArray(data[table]) ? data[table] : [];

    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    if (rows.length) {
      const values = rows.map(function(record) {
        return headers.map(function(header) { return cleanCell_(record[header]); });
      });
      sheet.getRange(2, 1, values.length, headers.length).setValues(values);
    }

    sheet.setFrozenRows(1);
  });
}

function cleanCell_(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number') return value;
  const text = String(value);
  if (/^[=+@]/.test(text)) return "'" + text;
  return text;
}

function output_(payload, callback) {
  const json = JSON.stringify(payload);
  if (callback) {
    return ContentService.createTextOutput(String(callback) + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
