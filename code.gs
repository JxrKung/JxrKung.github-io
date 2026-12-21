const EMP_SHEET = 'Employees';
const LOG_SHEET = 'Logs';
const FEED_SHEET = 'Feed';

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length > 0) sheet.appendRow(headers);
  }
  return sheet;
}

function sheetToObjects(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0];
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      let val = row[i];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      obj[h] = val;
    });
    return obj;
  });
}

function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';
  if (action === 'getState') {
    const empSheet = getOrCreateSheet(EMP_SHEET, ['id','name','dept','role','shiftStart','shiftEnd','shirt','hair','skin','acc','streak','onTimePct','onBreak']);
    const logSheet = getOrCreateSheet(LOG_SHEET, ['id','slipNo','empId','date','checkIn','checkOut','mode','status','note']);
    const feedSheet = getOrCreateSheet(FEED_SHEET, ['time','text','type']);

    const employees = sheetToObjects(empSheet).map(emp => ({
      ...emp,
      streak: Number(emp.streak) || 0,
      onTimePct: Number(emp.onTimePct) || 0,
      onBreak: String(emp.onBreak).toUpperCase() === 'TRUE'
    }));

    const logs = sheetToObjects(logSheet);
    const feed = sheetToObjects(feedSheet).reverse();

    return ContentService.createTextOutput(JSON.stringify({ employees, logs, feed }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'saveState' && body.state) {
      const s = body.state;

      const empSheet = getOrCreateSheet(EMP_SHEET, ['id','name','dept','role','shiftStart','shiftEnd','shirt','hair','skin','acc','streak','onTimePct','onBreak']);
      const empHeaders = ['id','name','dept','role','shiftStart','shiftEnd','shirt','hair','skin','acc','streak','onTimePct','onBreak'];
      empSheet.clearContents();
      empSheet.appendRow(empHeaders);
      (s.employees || []).forEach(emp => {
        empSheet.appendRow(empHeaders.map(h => emp[h] ?? ''));
      });

      const logSheet = getOrCreateSheet(LOG_SHEET, ['id','slipNo','empId','date','checkIn','checkOut','mode','status','note']);
      const logHeaders = ['id','slipNo','empId','date','checkIn','checkOut','mode','status','note'];
      logSheet.clearContents();
      logSheet.appendRow(logHeaders);
      (s.logs || []).forEach(log => {
        logSheet.appendRow(logHeaders.map(h => log[h] ?? ''));
      });

      const feedSheet = getOrCreateSheet(FEED_SHEET, ['time','text','type']);
      const feedHeaders = ['time','text','type'];
      feedSheet.clearContents();
      feedSheet.appendRow(feedHeaders);
      (s.feed || []).slice(0, 50).forEach(f => {
        feedSheet.appendRow(feedHeaders.map(h => f[h] ?? ''));
      });

      return ContentService.createTextOutput(JSON.stringify({ ok: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
