/**
 * Google Apps Script untuk RSVP Undangan Pernikahan
 * Deploy: Extensions > Apps Script > Deploy > New deployment > Web app
 * Execute as: Me, Who has access: Anyone
 * Paste URL ke enintaweddinginvite.html: INVITATION_CONFIG.rsvpEndpoint
 */

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const { name, status, guests, session, message, submittedAt } = payload;

    if (!name || !status) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: 'Nama dan status wajib diisi' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('RSVP');
    if (!sheet) {
      sheet = ss.insertSheet('RSVP');
      sheet.appendRow(['Timestamp', 'Nama', 'Status', 'Jumlah Tamu', 'Sesi', 'Ucapan', 'SubmittedAt']);
    }

    sheet.appendRow([
      new Date(),
      name,
      status,
      guests || 0,
      session || '',
      message || '',
      submittedAt || new Date().toISOString()
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  const action = e.parameter.action;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('RSVP');

  if (!sheet || sheet.getLastRow() === 0) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === 'list') {
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0];
    const data = rows.slice(1).reverse().map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ ok: false, error: 'Invalid action' }))
    .setMimeType(ContentService.MimeType.JSON);
}