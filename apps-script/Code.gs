// ================================================================
//  SALES DASHBOARD — Google Apps Script Backend (v2 - GET only)
// ================================================================

const SHEET_NAME = 'Companies';
const SECRET_KEY = 'sales2024secret'; // Must match index.html

function doGet(e) {
  try {
    if (e.parameter.key !== SECRET_KEY) return respond({ error: 'Unauthorized' });

    switch (e.parameter.action) {
      case 'getAll': return respond(getAll());
      case 'add':    return respond(addCompany(e.parameter));
      case 'update': return respond(updateCompany(e.parameter));
      case 'delete': return respond(deleteCompany(e.parameter));
      default:       return respond({ error: 'Unknown action' });
    }
  } catch (err) {
    return respond({ error: err.toString() });
  }
}

function getAll() {
  const sheet = getSheet();
  const rows  = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { companies: [] };

  const companies = rows.slice(1).map((row, i) => ({
    id:          i + 2,
    name:        row[0] || '',
    status:      row[1] || '',
    notes:       row[2] || '',
    dateAdded:   row[3] ? new Date(row[3]).toISOString() : '',
    lastUpdated: row[4] ? new Date(row[4]).toISOString() : ''
  }));

  return { companies };
}

function addCompany(p) {
  const sheet = getSheet();
  const now   = new Date();
  sheet.appendRow([p.name || '', p.status || 'Active', p.notes || '', now, now]);
  return { success: true };
}

function updateCompany(p) {
  const sheet     = getSheet();
  const row       = parseInt(p.id);
  const now       = new Date();
  const dateAdded = sheet.getRange(row, 4).getValue();
  sheet.getRange(row, 1, 1, 5).setValues([[p.name || '', p.status || 'Active', p.notes || '', dateAdded, now]]);
  return { success: true };
}

function deleteCompany(p) {
  getSheet().deleteRow(parseInt(p.id));
  return { success: true };
}

function getSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const header = sheet.getRange(1, 1, 1, 5);
    header.setValues([['Company Name', 'Status', 'Notes', 'Date Added', 'Last Updated']]);
    header.setFontWeight('bold');
    header.setBackground('#e8f0fe');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
