// Catatan Keuangan — API JSON untuk Google Spreadsheet (dipakai oleh PWA di GitHub Pages)
// Token rahasia TIDAK ditulis di sini: simpan di Project Settings -> Script properties (nama: TOKEN).
const SHEET_NAME = 'Transaksi';

function doGet() {
  return out_({ ok: true, data: 'API Catatan Keuangan aktif' });
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
    if (!token || b.token !== token) throw new Error('Token salah atau belum diatur di Script properties.');
    let data;
    if (b.action === 'list') data = list_();
    else if (b.action === 'add') data = add_(b.tx);
    else if (b.action === 'delete') data = del_(b.id);
    else throw new Error('Aksi tidak dikenal.');
    return out_({ ok: true, data: data });
  } catch (err) {
    return out_({ ok: false, error: err.message });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.appendRow(['ID', 'Tanggal', 'Jenis', 'Kategori', 'Jumlah', 'Catatan']);
    s.setFrozenRows(1);
    s.getRange('A1:F1').setFontWeight('bold').setBackground('#14263B').setFontColor('#ffffff');
    s.getRange('B:B').setNumberFormat('yyyy-mm-dd');
    s.getRange('E:E').setNumberFormat('#,##0');
    s.setColumnWidth(6, 260);
  }
  return s;
}

function list_() {
  const rows = sheet_().getDataRange().getValues();
  rows.shift();
  const tz = Session.getScriptTimeZone();
  return rows.filter(r => r[0]).map(r => ({
    id: String(r[0]),
    tanggal: Utilities.formatDate(new Date(r[1]), tz, 'yyyy-MM-dd'),
    jenis: r[2],
    kategori: r[3],
    jumlah: Number(r[4]),
    catatan: r[5] || ''
  }));
}

function add_(t) {
  const jumlah = Number(t && t.jumlah);
  if (!t || !t.tanggal || !['Pemasukan', 'Pengeluaran'].includes(t.jenis) || !t.kategori || !(jumlah > 0)) {
    throw new Error('Data belum lengkap. Isi tanggal, jenis, kategori, dan jumlah lebih dari 0.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([
      Utilities.getUuid(),
      new Date(t.tanggal + 'T00:00:00'),
      t.jenis,
      String(t.kategori).trim(),
      jumlah,
      String(t.catatan || '').trim()
    ]);
  } finally {
    lock.releaseLock();
  }
  return list_();
}

function del_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_();
    const ids = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
    const i = ids.indexOf(String(id));
    if (i > 0) s.deleteRow(i + 1);
  } finally {
    lock.releaseLock();
  }
  return list_();
}
