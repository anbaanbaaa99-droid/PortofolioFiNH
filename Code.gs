/**
 * Backend form kontak portofolio.
 * Pasang script ini dari Google Sheet: Extensions > Apps Script.
 * Pesan masuk disimpan di sheet "Pesan" dan diteruskan ke email Anda.
 */
const EMAIL_TO = 'fikrinurhahafasy@gmail.com';
const SHEET_NAME = 'Pesan';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return out({ ok: true }); // honeypot: bot terdeteksi
    const name = String(d.name || '').trim().slice(0, 100);
    const email = String(d.email || '').trim().slice(0, 120);
    const message = String(d.message || '').trim().slice(0, 2000);
    if (!name || !/^\S+@\S+\.\S+$/.test(email) || !message) {
      return out({ ok: false, error: 'Data tidak lengkap' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) sh.appendRow(['Waktu', 'Nama', 'Email', 'Pesan']);
    sh.appendRow([new Date(), name, email, message]);
    MailApp.sendEmail({
      to: EMAIL_TO,
      replyTo: email,
      subject: 'Pesan portofolio dari ' + name,
      body: 'Nama: ' + name + '\nEmail: ' + email + '\n\n' + message
    });
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function doGet() {
  return out({ ok: true, service: 'portfolio-contact' });
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
