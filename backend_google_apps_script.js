/**
 * =========================================================================
 * PANTAU PPI - RSUD EKA CANDRARINI
 * Backend Google Apps Script (Instalasi Lengkap Google Sheets)
 * =========================================================================
 * Cara Instalasi:
 * 1. Buat Google Spreadsheet baru di Google Drive Anda.
 * 2. Klik menu Ekstensi -> Apps Script.
 * 3. Hapus semua kode bawaan, lalu salin seluruh kode ini ke file Code.gs.
 * 4. Klik tanda (+) di samping Files -> pilih HTML -> beri nama persis "index"
 *    (nanti otomatis menjadi index.html), lalu tempelkan kode HTML PANTAU PPI.
 * 5. Pilih fungsi "setupDatabase" di toolbar atas -> klik Jalankan (Run) 1x.
 * 6. Klik Terapkan (Deploy) -> Deployment Baru -> Aplikasi Web (Web App).
 *    Atur Akses: "Siapa saja" -> Klik Terapkan -> Salin URL Web App.
 */

const SHEET_NAMES = {
  AUDIT: 'Data_Audit',
  UNIT: 'Master_Unit',
  INDIKATOR: 'Master_Indikator',
  CONFIG: 'Pengaturan'
};

/**
 * Menampilkan aplikasi web (index.html) saat URL Web App dibuka
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('PANTAU PPI - RSUD Eka Candrarini')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Inisialisasi otomatis struktur sheet & data awal (Jalankan 1x dari editor)
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet Data_Audit (mendukung foto & detail checklist)
  let shAudit = ss.getSheetByName(SHEET_NAMES.AUDIT);
  if (!shAudit) {
    shAudit = ss.insertSheet(SHEET_NAMES.AUDIT);
    shAudit.appendRow([
      'ID', 'Tanggal', 'Unit', 'Auditor', 'Jenis Audit',
      'Sesuai', 'Tidak Sesuai', 'Tidak Relevan', '% Kepatuhan',
      'Catatan', 'Rekomendasi', 'PIC', 'Target Selesai', 'Status TL',
      'Detail Indikator (JSON)', 'Detail Checklist (JSON)', 'Foto (Base64/URL)', 'Timestamp'
    ]);
    shAudit.getRange('A1:R1').setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    shAudit.setFrozenRows(1);
  }

  // 2. Sheet Master_Unit
  let shUnit = ss.getSheetByName(SHEET_NAMES.UNIT);
  if (!shUnit) {
    shUnit = ss.insertSheet(SHEET_NAMES.UNIT);
    shUnit.appendRow(['Nama Unit / Instalasi']);
    const defaultUnits = [
      ['IGD'], ['ICU'], ['OK (Kamar Operasi)'], ['Rawat Inap Bedah'],
      ['Rawat Inap Penyakit Dalam'], ['Rawat Inap Anak'], ['Poli Rawat Jalan'],
      ['Laboratorium'], ['Radiologi'], ['CSSD'], ['Laundry'], ['Gizi']
    ];
    shUnit.getRange(2, 1, defaultUnits.length, 1).setValues(defaultUnits);
    shUnit.getRange('A1').setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    shUnit.setFrozenRows(1);
  }

  // 3. Sheet Master_Indikator (mendukung indikator spesifik per unit)
  let shInd = ss.getSheetByName(SHEET_NAMES.INDIKATOR);
  if (!shInd) {
    shInd = ss.insertSheet(SHEET_NAMES.INDIKATOR);
    shInd.appendRow(['Unit', 'Indikator Utama', 'Sub Indikator']);
    const defaultInd = [
      ['DEFAULT', 'Kebersihan Tangan (Hand Hygiene)', 'Melakukan 5 Momen Kebersihan Tangan dengan tepat'],
      ['DEFAULT', 'Kebersihan Tangan (Hand Hygiene)', 'Melakukan 6 Langkah Kebersihan Tangan sesuai standar'],
      ['DEFAULT', 'Kebersihan Tangan (Hand Hygiene)', 'Ketersediaan handrub / sabun & tisu sekali pakai memadai'],
      ['DEFAULT', 'Penggunaan APD (Alat Pelindung Diri)', 'Menggunakan APD sesuai indikasi dan jenis tindakan'],
      ['DEFAULT', 'Penggunaan APD (Alat Pelindung Diri)', 'Melepas APD dengan urutan yang benar tanpa kontaminasi'],
      ['DEFAULT', 'Pengelolaan Limbah & Benda Tajam', 'Pemilahan limbah infeksius dan non-infeksius sesuai warna kantong'],
      ['DEFAULT', 'Pengelolaan Limbah & Benda Tajam', 'Safety box terisi maksimal 3/4 dan tidak ada recapping jarum'],
      ['DEFAULT', 'Dekontaminasi Peralatan & Lingkungan', 'Pembersihan permukaan lingkungan sekitar pasien rutin dilakukan'],
      ['DEFAULT', 'Dekontaminasi Peralatan & Lingkungan', 'Penyimpanan alat steril rapi dan tidak melewati tanggal kedaluwarsa']
    ];
    shInd.getRange(2, 1, defaultInd.length, 3).setValues(defaultInd);
    shInd.getRange('A1:C1').setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    shInd.setFrozenRows(1);
  }

  // 4. Sheet Pengaturan
  let shConf = ss.getSheetByName(SHEET_NAMES.CONFIG);
  if (!shConf) {
    shConf = ss.insertSheet(SHEET_NAMES.CONFIG);
    shConf.appendRow(['Key', 'Value']);
    shConf.appendRow(['TARGET_KEPATUHAN', 85]);
    shConf.appendRow(['KODE_AKSES', 'ppirsec123']);
    shConf.getRange('A1:B1').setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    shConf.setFrozenRows(1);
  }

  return 'Database PANTAU PPI berhasil diinisialisasi!';
}

/**
 * Mengambil seluruh data awal untuk dikirim ke Frontend
 */
function getInitialData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Target
    const shConf = ss.getSheetByName(SHEET_NAMES.CONFIG);
    const target = shConf ? Number(shConf.getRange('B2').getValue()) || 85 : 85;

    // Units
    const shUnit = ss.getSheetByName(SHEET_NAMES.UNIT);
    const unitVals = shUnit && shUnit.getLastRow() > 1 ? shUnit.getRange(2, 1, shUnit.getLastRow() - 1, 1).getValues() : [];
    const units = unitVals.map(r => r[0]).filter(Boolean);

    // Indikators (default & per unit)
    const shInd = ss.getSheetByName(SHEET_NAMES.INDIKATOR);
    const indVals = shInd && shInd.getLastRow() > 1 ? shInd.getRange(2, 1, shInd.getLastRow() - 1, 3).getValues() : [];
    const defaultMap = {};
    const unitIndMap = {};

    indVals.forEach(r => {
      const unitKey = String(r[0] || 'DEFAULT').trim();
      const main = String(r[1] || '').trim();
      const sub = String(r[2] || '').trim();
      if (!main || !sub) return;

      if (unitKey === 'DEFAULT') {
        if (!defaultMap[main]) defaultMap[main] = [];
        defaultMap[main].push(sub);
      } else {
        if (!unitIndMap[unitKey]) unitIndMap[unitKey] = {};
        if (!unitIndMap[unitKey][main]) unitIndMap[unitKey][main] = [];
        unitIndMap[unitKey][main].push(sub);
      }
    });

    const indikators = Object.keys(defaultMap).map(k => ({ main: k, subs: defaultMap[k] }));
    const unitIndikators = {};
    Object.keys(unitIndMap).forEach(u => {
      unitIndikators[u] = Object.keys(unitIndMap[u]).map(k => ({ main: k, subs: unitIndMap[u][k] }));
    });

    // Audits
    const shAudit = ss.getSheetByName(SHEET_NAMES.AUDIT);
    const auditVals = shAudit && shAudit.getLastRow() > 1 ? shAudit.getRange(2, 1, shAudit.getLastRow() - 1, 17).getValues() : [];
    const audits = auditVals.map(r => ({
      id: r[0],
      tanggal: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[1]),
      unit: r[2],
      auditor: r[3],
      jenis: r[4],
      sesuai: Number(r[5]) || 0,
      tidakSesuai: Number(r[6]) || 0,
      tidakRelevan: Number(r[7]) || 0,
      catatan: r[9] || '',
      rekomendasi: r[10] || '',
      pic: r[11] || '',
      targetSelesai: r[12] instanceof Date ? Utilities.formatDate(r[12], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[12] || ''),
      statusTL: r[13] || 'Belum Selesai',
      detailIndikator: r[14] ? JSON.parse(r[14]) : {},
      detailChecklist: r[15] ? JSON.parse(r[15]) : [],
      foto: r[16] || ''
    })).reverse();

    return { success: true, target, units, indikators, unitIndikators, audits };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Menyimpan hasil audit baru ke Google Sheets
 */
function saveAudit(data) {
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.AUDIT);
    const total = data.sesuai + data.tidakSesuai;
    const pct = total > 0 ? Math.round((data.sesuai / total) * 100) : 0;

    sh.appendRow([
      data.id, data.tanggal, data.unit, data.auditor, data.jenis,
      data.sesuai, data.tidakSesuai, data.tidakRelevan, pct + '%',
      data.catatan, data.rekomendasi, data.pic, data.targetSelesai,
      data.statusTL,
      JSON.stringify(data.detailIndikator || {}),
      JSON.stringify(data.detailChecklist || []),
      data.foto || '',
      new Date()
    ]);

    return { success: true, message: 'Data audit berhasil disimpan ke Google Sheets.' };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Memperbarui status Tindak Lanjut (Selesai / Belum Selesai)
 */
function updateStatusTL(auditId, newStatus) {
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.AUDIT);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: false, message: 'Data kosong.' };
    const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === auditId) {
        sh.getRange(i + 2, 14).setValue(newStatus);
        return { success: true };
      }
    }
    return { success: false, message: 'ID Audit tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Menghapus data audit berdasarkan ID
 */
function deleteAudit(auditId) {
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.AUDIT);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: false, message: 'Data kosong.' };
    const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === auditId) {
        sh.deleteRow(i + 2);
        return { success: true };
      }
    }
    return { success: false, message: 'ID Audit tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Memperbarui target kepatuhan PPI
 */
function saveTarget(val) {
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
    sh.getRange('B2').setValue(Number(val));
    return { success: true };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}