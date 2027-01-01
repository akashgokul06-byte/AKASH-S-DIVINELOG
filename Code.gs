const HEAD = ['ID','Date','Temple','Place','Ticket rate','Rating','Entry','Exit','History','Photo','Location'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'geocode') {
      const geo = Maps.newGeocoder().setRegion('in');
      return out({ points: d.queries.slice(0, 20).map(q => {
        const r = geo.geocode(q).results[0];
        return r ? [r.geometry.location.lat, r.geometry.location.lng] : null;
      }) });
    }
    lock.waitLock(30000);
    const sh = sheet();
    const rows = sh.getDataRange().getDisplayValues().slice(1);
    if (d.action === 'list') return out({ rows: rows });
    if (d.action === 'pdf') return out(makePdf(rows, d.from, d.to));
    const i = rows.findIndex(r => r[0] === (d.visit ? d.visit.id : d.id));
    if (d.action === 'photo') {
      const m = i < 0 ? null : String(rows[i][9]).match(/[-\w]{25,}/);
      if (!m) return out({ error: 'Photo not found' });
      return out({ image: Utilities.base64Encode(DriveApp.getFileById(m[0]).getBlob().getBytes()) });
    }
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

function makePdf(rows, from, to) {
  const list = rows.filter(r => (!from || r[1] >= from) && (!to || r[1] <= to))
    .sort((a, b) => (b[1] + b[6]).localeCompare(a[1] + a[6]));
  if (!list.length) return { error: 'No visits in these dates' };
  const nice = d => d.split('-').reverse().join('-');
  const doc = DocumentApp.create("AKASH'S DIVINELOG report");
  const body = doc.getBody();
  const INK = '#3b2412', RED = '#7a1f12', PAPER = '#f3e3bd', FONT = 'IM Fell English';
  const style = (p, size, color, url) => {
    p.setLinkUrl(url || null);
    p.editAsText().setFontFamily(FONT).setFontSize(size).setForegroundColor(color);
    return p;
  };
  const centre = (text, size, color) => style(body.appendParagraph(text), size, color)
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  centre("❈ AKASH'S DIVINELOG ❈", 26, RED);
  centre('A RECORD OF SACRED VISITS', 13, INK);
  centre((from || to ? (from ? nice(from) : 'START') + ' TO ' + (to ? nice(to) : 'TODAY') : 'ALL VISITS') + ' | TOTAL: ' + list.length, 11, INK);
  list.forEach((r, n) => {
    const [, date, temple, place, rate, , entry, exit, history, photo, gps] = r;
    centre('~ ❈ ~', 12, RED);
    const table = body.appendTable();
    table.setBorderColor('#8a5a2b').setBorderWidth(1.5);
    const cell = table.appendTableRow().appendTableCell();
    cell.setBackgroundColor(PAPER).setPaddingTop(10).setPaddingBottom(10).setPaddingLeft(14).setPaddingRight(14);
    const head = cell.getChild(0).asParagraph();
    head.setText((n + 1) + '. ' + temple);
    style(head, 17, RED);
    const line = (text, url) => style(cell.appendParagraph(text), 12, url ? RED : INK, url);
    line('PLACE: ' + place + '\rDATE: ' + nice(date) + (entry ? '\rENTRY: ' + entry : '') + (exit ? '\rEXIT: ' + exit : '') + (rate ? '\rTICKET: ₹' + rate : ''));
    if (history) line('STHALA HISTORY: ' + history);
    if (gps) line('➤ OPEN LOCATION IN MAPS', 'https://www.google.com/maps?q=' + gps);
    const m = String(photo).match(/[-\w]{25,}/);
    if (m) {
      try {
        DriveApp.getFileById(m[0]).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        line('➤ OPEN STHALA HISTORY PHOTO', photo);
      } catch (e) { line('PHOTO COULD NOT BE SHARED'); }
    }
  });
  doc.saveAndClose();
  const file = DriveApp.getFileById(doc.getId());
  const pdf = Utilities.base64Encode(file.getAs('application/pdf').getBytes());
  file.setTrashed(true);
  return { pdf: pdf };
}

// Run this once from the editor to allow PDF permissions
function allowPdf() {
  const doc = DocumentApp.create('permission check');
  DriveApp.getFileById(doc.getId()).setTrashed(true);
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
