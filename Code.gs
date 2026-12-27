const HEAD = ['ID','Date','Temple','Place','Ticket rate','Rating','Entry','Exit','History','Photo','Location'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    lock.waitLock(30000);
    const sh = sheet();
    const rows = sh.getDataRange().getDisplayValues().slice(1);
    if (d.action === 'list') return out({ rows: rows });
    const i = rows.findIndex(r => r[0] === (d.visit ? d.visit.id : d.id));
    if (d.action === 'delete') {
      if (i < 0) return out({ ok: true });
      trash(rows[i][9]);
      sh.deleteRow(i + 2);
      return out({ ok: true });
    }
    if (d.action === 'save') {
      const v = d.visit;
      let photo = i < 0 ? '' : rows[i][9];
      if (v.photo) {
        const blob = Utilities.newBlob(Utilities.base64Decode(v.photo), 'image/jpeg', v.temple + ' ' + v.date + '.jpg');
        const url = folder().createFile(blob).getUrl();
        trash(photo);
        photo = url;
      }
      const row = [v.id, v.date, v.temple, v.place, v.rate, v.rating, v.entry, v.exit, v.history, photo, v.gps || '']
        .map(x => /^[=+\-@]/.test(String(x)) ? "'" + x : x);
      if (i < 0) sh.appendRow(row);
      else sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return out({ ok: true });
    }
    return out({ error: 'Unknown action' });
  } catch (err) {
    return out({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function trash(url) {
  const m = String(url).match(/[-\w]{25,}/);
  if (m) DriveApp.getFileById(m[0]).setTrashed(true);
}

// Uses the attached Sheet, or creates one the first time
function book() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create("AKASH'S DIVINELOG");
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet() {
  const ss = book();
  let sh = ss.getSheetByName('Visits');
  if (!sh) {
    sh = ss.insertSheet('Visits');
    sh.getRange('A:J').setNumberFormat('@');
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
  }
  if (!sh.getRange('K1').getValue()) {
    sh.getRange('K:K').setNumberFormat('@');
    sh.getRange('K1').setValue('Location');
  }
  return sh;
}

function folder() {
  const it = DriveApp.getFoldersByName("AKASH'S DIVINELOG Photos");
  return it.hasNext() ? it.next() : DriveApp.createFolder("AKASH'S DIVINELOG Photos");
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
