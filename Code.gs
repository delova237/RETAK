const KOLOM = {
  Aspirasi: ['Tanggal','Kode','Nama','NIM','Cerita','VN','Butuh solusi','Status','Balasan'],
  Pengisi: ['Nama','NIM']
};

// Jalankan SEKALI dari editor Apps Script
function setup() { sheet('Aspirasi'); sheet('Pengisi'); folder(); }

function sheet(nama) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(nama);
  if (!s) { s = ss.insertSheet(nama); s.appendRow(KOLOM[nama]); s.setFrozenRows(1); }
  return s;
}

function folder() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('folderId');
  if (id) return DriveApp.getFolderById(id);
  const f = DriveApp.createFolder('VN Serap Aspirasi');
  p.setProperty('folderId', f.getId());
  return f;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('Serap Aspirasi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Dipakai kalau tampilannya di GitHub Pages
function doPost(e) {
  let hasil;
  try {
    const d = JSON.parse(e.postData.contents);
    hasil = { ok: true, data: d.aksi === 'cek' ? cek(d.kode) : kirim(d.data) };
  } catch (err) { hasil = { ok: false, pesan: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(hasil))
    .setMimeType(ContentService.MimeType.JSON);
}

// Tanda ' mencegah isian dibaca sebagai rumus
const teks = (v, maks) => "'" + String(v || '').trim().slice(0, maks);

function kirim(d) {
  if (!String(d.nama || '').trim() || !String(d.nim || '').trim()) throw new Error('Nama dan NIM wajib diisi');
  if (!String(d.cerita || '').trim() && !d.audio) throw new Error('Tulis cerita atau lampirkan VN');
  if (d.audio && d.audio.length > 3000000) throw new Error('VN terlalu panjang');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const kode = Utilities.getUuid().slice(0, 8).toUpperCase();
    let url = '';
    if (d.audio) {
      const blob = Utilities.newBlob(Utilities.base64Decode(d.audio), 'audio/wav', kode + '.wav');
      url = folder().createFile(blob).getUrl();
    }
    sheet('Aspirasi').appendRow([
      Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'), teks(kode, 8),
      d.anonim ? 'Anonim' : teks(d.nama, 80), d.anonim ? '' : teks(d.nim, 30),
      teks(d.cerita, 3000), url, d.solusi ? 'Ya' : 'Tidak', 'Masuk', ''
    ]);
    // Daftar pengisi dipisah dan diurutkan agar urutannya tidak bisa dicocokkan
    const p = sheet('Pengisi');
    const nim = String(d.nim).trim();
    if (!p.getDataRange().getValues().some(r => String(r[1]) === nim)) {
      p.appendRow([teks(d.nama, 80), teks(nim, 30)]);
      if (p.getLastRow() > 2) p.getRange(2, 1, p.getLastRow() - 1, 2).sort(1);
    }
    return kode;
  } finally { lock.releaseLock(); }
}

function cek(kode) {
  const k = String(kode || '').trim().toUpperCase();
  const r = sheet('Aspirasi').getDataRange().getValues().slice(1).find(x => x[1] === k);
  if (!r) throw new Error('Kode tidak ditemukan');
  return { status: r[7], balasan: r[8] };
}
