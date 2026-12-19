/**
 * jktrent.s24ultra — backend Google Apps Script
 * ------------------------------------------------------------
 * Fungsi:
 *   GET  ?stok=1    → daftar ketersediaan unit (JSON) dari tab "Ketersediaan"
 *   GET  ?hitung=1  → jumlah baris di tab "Data Sewa" (untuk angka customer)
 *   POST (JSON)     → simpan data sewa ke tab "Data Sewa"
 *
 * CARA PASANG (sekali saja):
 *   1. Buat Google Sheet baru → menu Extensions › Apps Script.
 *   2. Hapus isi Code.gs bawaan, tempel seluruh file ini, lalu Save.
 *   3. Di atas editor pilih fungsi "setup" → Run → izinkan akses (Review permissions).
 *      Ini membuat tab "Ketersediaan" dan "Data Sewa" lengkap dengan judul kolom.
 *   4. Isi tab "Ketersediaan": satu baris per kombinasi event + tipe HP.
 *      Kolom status: available (tersedia) atau booked (penuh).
 *   5. Deploy › New deployment › pilih tipe "Web app".
 *        Execute as     : Me
 *        Who has access : Anyone
 *      Klik Deploy, salin "Web app URL" (berakhiran /exec).
 *   6. Tempel URL itu ke CONFIG.endpoint di index.html.
 *
 * Kalau kode ini diubah nanti: Deploy › Manage deployments › edit (ikon pensil)
 * › Version: New version › Deploy. URL tetap sama.
 */

const SHEET_STOK = 'Ketersediaan';
const SHEET_SEWA = 'Data Sewa';
const HEAD_STOK = ['event', 'model', 'status'];
const HEAD_SEWA = ['waktu', 'kode', 'event', 'model', 'nama', 'instagram', 'no_hp', 'alamat',
                   'section_tiket', 'kontak_darurat', 'identitas', 'pengiriman_file', 'status_admin'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [[SHEET_STOK, HEAD_STOK], [SHEET_SEWA, HEAD_SEWA]].forEach(([name, head]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(head);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  const stok = ss.getSheetByName(SHEET_STOK);
  if (stok.getLastRow() === 1) {
    stok.getRange(2, 1, 2, 3).setValues([
      ['Konser A — 10 Jan 2027', 'Samsung Galaxy S25 Ultra', 'available'],
      ['Konser A — 10 Jan 2027', 'iPhone 17 Pro Max', 'booked']
    ]);
  }
  // dropdown status
  stok.getRange('C2:C').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['available', 'booked'], true).build());
  ss.getSheetByName(SHEET_SEWA).getRange('M2:M').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['baru', 'dikonfirmasi', 'diambil', 'selesai', 'batal'], true).build());
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (p.stok) {
    const rows = ss.getSheetByName(SHEET_STOK).getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() && String(r[1]).trim())
      .map(r => ({ event: String(r[0]).trim(), model: String(r[1]).trim(), status: String(r[2]).trim().toLowerCase() }));
    return json({ ok: true, rows });
  }
  if (p.hitung) {
    return json({ ok: true, count: Math.max(0, ss.getSheetByName(SHEET_SEWA).getLastRow() - 1) });
  }
  return json({ ok: true, info: 'jktrent.s24ultra API aktif' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // validasi sederhana
    const wajib = ['event', 'model', 'nama', 'ig', 'hp', 'alamat', 'darurat'];
    const kurang = wajib.filter(k => !String(d[k] || '').trim());
    if (kurang.length) return json({ ok: false, error: 'Data belum lengkap: ' + kurang.join(', ') });
    if (!/^(\+62|62|0)8\d{7,12}$/.test(String(d.hp).replace(/[\s-]/g, '')))
      return json({ ok: false, error: 'Nomor HP tidak valid' });

    // cek unit masih tersedia
    const stok = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_STOK).getDataRange().getValues();
    const row = stok.find(r => String(r[0]).trim() === d.event && String(r[1]).trim() === d.model);
    if (row && String(row[2]).toLowerCase() !== 'available')
      return json({ ok: false, error: 'Maaf, unit ini baru saja penuh untuk event tersebut.' });

    const kode = 'JKT-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyMMdd') + '-' +
                 Math.random().toString(36).slice(2, 6).toUpperCase();
    // tanda ' di depan agar nomor HP tidak kehilangan angka 0
    const clean = v => String(v || '').slice(0, 500).replace(/^[=+\-@]/, "'$&");
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SEWA).appendRow([
      new Date(), kode, clean(d.event), clean(d.model), clean(d.nama), clean(d.ig), "'" + String(d.hp),
      clean(d.alamat), clean(d.tiket), clean(d.darurat), clean(d.identitas), clean(d.file), 'baru'
    ]);
    return json({ ok: true, kode });
  } catch (err) {
    return json({ ok: false, error: 'Server sibuk, coba lagi.' });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Merapikan tampilan Sheet: header berwarna, baris belang, lebar kolom,
 * warna status otomatis, format tanggal. Aman dijalankan berulang kali.
 */
function styleSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const BLUE = '#2b3cff', PINK = '#ff2e63', INK = '#16132a';

  const base = (sh, head, widths, headColor) => {
    const n = head.length, maxR = sh.getMaxRows();
    sh.setFrozenRows(1);
    sh.setHiddenGridlines(true);
    // header
    sh.setRowHeight(1, 40);
    sh.getRange(1, 1, 1, n).setValues([head.map(h => h.replace(/_/g, ' ').toUpperCase())])
      .setBackground(headColor).setFontColor('#ffffff').setFontWeight('bold')
      .setFontFamily('Plus Jakarta Sans').setFontSize(10)
      .setVerticalAlignment('middle').setHorizontalAlignment('center');
    // isi
    const body = sh.getRange(2, 1, maxR - 1, n);
    body.setFontFamily('Plus Jakarta Sans').setFontSize(10).setFontColor(INK)
      .setVerticalAlignment('middle');
    sh.setRowHeightsForced(2, maxR - 1, 30);
    // baris belang
    sh.getBandings().forEach(b => b.remove());
    sh.getRange(1, 1, maxR, n).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
      .setHeaderRowColor(headColor).setFirstRowColor('#ffffff').setSecondRowColor('#f4f5ff');
    // garis tipis
    sh.getRange(1, 1, maxR, n).setBorder(true, true, true, true, true, true, '#e3e5f5', SpreadsheetApp.BorderStyle.SOLID);
    widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
    // sembunyikan kolom kosong di kanan
    if (sh.getMaxColumns() > n) sh.hideColumns(n + 1, sh.getMaxColumns() - n);
  };

  const chip = (range, text, bg, fg) => SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(text).setBackground(bg).setFontColor(fg).setBold(true).setRanges([range]).build();

  // ---- Ketersediaan
  const st = ss.getSheetByName(SHEET_STOK);
  st.setTabColor(BLUE);
  base(st, HEAD_STOK, [260, 230, 130], BLUE);
  const stRange = st.getRange('C2:C');
  stRange.setHorizontalAlignment('center');
  st.setConditionalFormatRules([
    chip(stRange, 'available', '#d8f8e4', '#0b6b33'),
    chip(stRange, 'booked', '#ffe0e7', '#a3123b')
  ]);

  // ---- Data Sewa
  const sw = ss.getSheetByName(SHEET_SEWA);
  sw.setTabColor(PINK);
  base(sw, HEAD_SEWA, [140, 140, 200, 190, 160, 140, 130, 240, 120, 190, 130, 170, 130], PINK);
  sw.setFrozenColumns(2);
  sw.getRange('A2:A').setNumberFormat('dd mmm yyyy, HH:mm');
  sw.getRange('B2:B').setFontWeight('bold').setFontColor(BLUE);
  sw.getRange('H2:H').setWrap(true);
  const adm = sw.getRange('M2:M');
  adm.setHorizontalAlignment('center');
  sw.setConditionalFormatRules([
    chip(adm, 'baru', '#fff3c4', '#7a5a00'),
    chip(adm, 'dikonfirmasi', '#e8eaff', '#2b3cff'),
    chip(adm, 'diambil', '#e6f0ff', '#0b4f8a'),
    chip(adm, 'selesai', '#d8f8e4', '#0b6b33'),
    chip(adm, 'batal', '#eeeeee', '#666666')
  ]);

  // urutan tab: Ketersediaan, Data Sewa, lalu sisanya
  ss.setActiveSheet(st); ss.moveActiveSheet(1);
  ss.setActiveSheet(sw); ss.moveActiveSheet(2);
  ss.setActiveSheet(st);
}
