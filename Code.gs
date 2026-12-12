// Tempel di Google Sheets: Ekstensi > Apps Script
const JUMLAH_SOAL = 14;

function doPost(e) {
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Rekap') || ss.insertSheet('Rekap');
    if (sh.getLastRow() === 0) {
      const judul = ['Waktu', 'ID', 'Nama', 'Kelas', 'Benar', 'Nilai', 'Salah langkah neraca'];
      for (let i = 1; i <= JUMLAH_SOAL; i++) judul.push('Soal ' + i);
      judul.push('Definisi PLSV', 'Cara menyelesaikan', 'Soal cerita');
      sh.appendRow(judul);
      sh.setFrozenRows(1);
    }
    // cegah isian siswa dibaca sebagai rumus
    const aman = v => /^[=+\-@]/.test(String(v)) ? "'" + v : v;
    const baris = [new Date(), d.id, d.nama, d.kelas, d.skor,
      Math.round(d.skor / d.total * 100), d.salah];
    for (let i = 0; i < JUMLAH_SOAL; i++) baris.push(d.jawab[i] || '');
    baris.push(d.a, d.b, d.c);
    const isi = baris.map((v, i) => i === 0 ? v : aman(v));

    // kirim ulang dari siswa yang sama memperbarui barisnya
    const ids = sh.getRange(1, 2, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
    const n = ids.indexOf(String(d.id));
    if (n > 0) sh.getRange(n + 1, 1, 1, isi.length).setValues([isi]);
    else sh.appendRow(isi);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    kunci.releaseLock();
  }
}
