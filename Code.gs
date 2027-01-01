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
    if (d.action === 'resolve') return out(resolve(d.text));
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

function coords(text) {
  let t = String(text);
  try { t = decodeURIComponent(t); } catch (e) {}
  const num = '(-?\\d{1,3}\\.\\d+)';
  for (const re of ['!3d' + num + '!4d' + num, '[?&](?:q|ll|query|destination)=(?:loc:)?' + num + ',[ +]*' + num,
    '^\\s*' + num + '\\s*,\\s*' + num + '\\s*$', '/(?:search|place)/' + num + ',[ +]*' + num, '@' + num + ',' + num]) {
    const m = t.match(new RegExp(re));
    if (m && Math.abs(m[1]) <= 90 && Math.abs(m[2]) <= 180) return (+m[1]).toFixed(6) + ',' + (+m[2]).toFixed(6);
  }
  return '';
}

// Opens a short Google Maps share link and reads the location from it
function resolve(text) {
  const link = String(text).match(/https:\/\/(?:maps\.app\.goo\.gl|goo\.gl\/maps)\/[^\s]+/i);
  if (!link) return { error: 'No location found. Paste a Google Maps share link or coordinates like 13.33,80.02' };
  let url = link[0];
  for (let i = 0; i < 4; i++) {
    const res = UrlFetchApp.fetch(url, { followRedirects: false, muteHttpExceptions: true });
    const next = res.getHeaders()['Location'];
    if (!next || !/^https:\/\/([\w-]+\.)*google\.[a-z.]+\//i.test(next)) break;
    url = next;
    const found = coords(url);
    if (found) return { gps: found };
  }
  const name = url.match(/[?&]q=([^&]+)/) || url.match(/\/place\/([^\/?]+)/);
  if (name) {
    const r = Maps.newGeocoder().setRegion('in').geocode(decodeURIComponent(name[1].replace(/\+/g, ' '))).results[0];
    if (r) return { gps: r.geometry.location.lat.toFixed(6) + ',' + r.geometry.location.lng.toFixed(6) };
  }
  return { error: 'Could not find the location in that link. Paste the coordinates instead' };
}

// Run once from the editor to allow opening short links
function allowLinks() {
  UrlFetchApp.fetch('https://maps.app.goo.gl', { muteHttpExceptions: true });
}

function makePdf(rows, from, to) {
  const list = rows.filter(r => (!from || r[1] >= from) && (!to || r[1] <= to))
    .sort((a, b) => (b[1] + b[6]).localeCompare(a[1] + a[6]));
  if (!list.length) return { error: 'No visits in these dates' };
  const nice = d => d.split('-').reverse().join('-');
  const esc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const link = (label, url) => '<p><b>' + label + '</b><br><a href="' + esc(url) + '">' + esc(url) + '</a></p>';
  const cards = list.map((r, n) => {
    const [, date, temple, place, rate, , entry, exit, history, photo, gps] = r;
    const lines = ['PLACE: ' + place, 'DATE: ' + nice(date), entry && 'ENTRY: ' + entry, exit && 'EXIT: ' + exit, rate && 'TICKET: ₹' + rate];
    let html = '<h2>' + (n + 1) + '. ' + esc(temple) + '</h2><p>' + lines.filter(Boolean).map(esc).join('<br>') + '</p>';
    if (history) html += '<p>STHALA HISTORY: ' + esc(history).replace(/\n/g, '<br>') + '</p>';
    if (gps) html += link('LOCATION IN MAPS', 'https://www.google.com/maps?q=' + gps);
    const m = String(photo).match(/[-\w]{25,}/);
    if (m) {
      try {
        DriveApp.getFileById(m[0]).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        html += link('STHALA HISTORY PHOTO', photo);
      } catch (e) { html += '<p>PHOTO COULD NOT BE SHARED</p>'; }
    }
    return '<table width="100%" cellpadding="14" cellspacing="0" border="2" bordercolor="#8a5a2b" bgcolor="#f3e3bd"><tr><td>' + html + '</td></tr></table><p align="center">~ ❈ ~</p>';
  }).join('');
  const range = from || to ? (from ? nice(from) : 'START') + ' TO ' + (to ? nice(to) : 'TODAY') : 'ALL VISITS';
  const page = '<html><head><meta charset="utf-8"><style>body{font-family:Georgia,serif;color:#3b2412}h1,h2{color:#7a1f12}a{color:#7a1f12}</style></head><body>' +
    '<h1 align="center">❈ AKASH\'S DIVINELOG ❈</h1><p align="center">A RECORD OF SACRED VISITS<br>' + range + ' | TOTAL: ' + list.length + '</p>' + cards + '</body></html>';
  const pdf = Utilities.newBlob(page, 'text/html', 'report.html').getAs('application/pdf');
  return { pdf: Utilities.base64Encode(pdf.getBytes()) };
}

// Run this from the editor to check that the PDF can be made
function testPdf() {
  const rows = sheet().getDataRange().getDisplayValues().slice(1);
  const result = makePdf(rows, '', '');
  Logger.log(result.pdf ? 'PDF OK, size ' + result.pdf.length : result.error);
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
