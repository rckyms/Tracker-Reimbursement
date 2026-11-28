/*** ==========================================
 * FILE: Setup.gs — Database Migration & Setup
 * VERSI: 4.0.1
 * 
 * 📝 CHANGE LOG / RIWAYAT PEMBARUAN:
 * ---------------------------------------------------------
 * [V4.0.1] - 15 Nov 2026
 * - ADDED: Fungsi migrateV4_AutoRecon (Migrasi aman tanpa hapus data).
 * - ADDED: Sheet "BankMutations" untuk log email mutasi.
 * - ADDED: Kolom "No Referensi Bank" & "ID Recon" di Sheet Reimbursement.
 * - ADDED: Fungsi setEmailTriggers() dipindah dari Code.gs ke Setup.gs.
 * - CHANGED: Trigger email otomatis dipasang saat setupDatabase/migrasi.
 * ---------------------------------------------------------
 * [V3.0.0] - Sebelumnya
 * - Setup database dasar Reimbursement, POS, dan Auto Recon awal.
 * ========================================== */

// ==========================================
// FUNGSI UTAMA: SETUP DATABASE BARU
// ==========================================
function setupDatabase() {
  let ss;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (!ss) ss = SpreadsheetApp.create('DB Reimbursement Fix');

  const existingReimb = ss.getSheetByName('Reimbursement');
  if (existingReimb && existingReimb.getLastRow() > 1) {
    const jumlahBaris = existingReimb.getLastRow() - 1;
    const msg =
      '⚠️ SETUP DIBATALKAN\n\n' +
      'Spreadsheet ini sudah memiliki data di sheet "Reimbursement" (' +
      jumlahBaris + ' baris).\n\n' +
      'setupDatabase() akan MENGHAPUS SEMUA DATA jika dilanjutkan.\n\n' +
      'Jika Anda ingin:\n' +
      '• Update struktur DB saja → jalankan "migrateV4_AutoRecon()"\n' +
      '• Reset total (hati-hati!) → hapus dulu semua data manual\n\n' +
      'URL: ' + ss.getUrl();
    try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
    return {
      ok: false,
      message: 'Setup dibatalkan: data sudah ada. Jalankan migrateV4_AutoRecon().',
      url: ss.getUrl()
    };
  }

  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  // 1. Setup sheet inti Reimbursement
  _setupSheetReimbursement(ss); // Ini sudah 16 kolom (V4)
  _setupSheetMasterKategori(ss);
  _setupSheetRecycleBin(ss);

  // 2. Auto-migrate ke V2 (Tambahan kolom tanggal update)
  try { migrateV2(); } catch (e) { console.log('Warning migrateV2: ' + e.message); }

  // 3. Setup database POS
  try { setupPosDatabase(); } catch (e) { console.log('Warning setupPosDatabase: ' + e.message); }

  // 4. Setup fitur baru V4 (Bank Mutations & ID Recon)
  try { migrateV4_AutoRecon(); } catch (e) { console.log('Warning migrateV4: ' + e.message); }

  // 5. Pasang trigger email otomatis
  try { setEmailTriggers(); } catch (e) { console.log('Warning trigger: ' + e.message); }

  // 6. Hapus Sheet1 default
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) ss.deleteSheet(defaultSheet);

  // 7. Aktifkan sheet Reimbursement
  ss.setActiveSheet(ss.getSheetByName('Reimbursement'));

  // 8. Notifikasi
  try {
    SpreadsheetApp.getUi().alert(
      '✅ Setup selesai!\n\n' +
      'Sheet yang dibuat:\n\n' +
      'REIMBURSEMENT & AUTO RECON:\n' +
      '• Reimbursement (16 kolom)\n' +
      '• BankMutations (Log Email Mutasi + ID Recon)\n' +
      '• MasterKategori (7 kategori default)\n' +
      '• RecycleBin, Status_History, Search_History, Saved_Search\n' +
      '• Backup_Settings, Backup_History, Restore_History, Setting\n\n' +
      'BILL CUSTOM POS:\n' +
      '• PosSettings, PosTransactions, PosDetail, PosMenu\n\n' +
      'URL:\n' + ss.getUrl()
    );
  } catch (e) {}

  return {
    ok: true,
    message: 'Setup berhasil. Database Reimbursement + POS + Auto Recon siap dipakai.',
    url: ss.getUrl(),
    id: ss.getId()
  };
}

// ==========================================
// SETUP SHEET: REIMBURSEMENT (16 kolom - V4)
// ==========================================
function _setupSheetReimbursement(ss) {
  const NAME = 'Reimbursement';
  let sh = ss.getSheetByName(NAME);
  if (!sh) sh = ss.insertSheet(NAME); else sh.clear();

  const headers = [[
    'ID', 'Timestamp', 'Tanggal Reimbursement', 'Kategori', 'Sub Kategori',
    'Deskripsi', 'Nilai (KM / Jumlah RP)', 'Tarif', 'Total', 'Status',
    'Tanggal Cair', 'Bukti', 'Catatan', 'Tanggal Update Status', 'No Referensi Bank', 'ID Recon'
  ]];

  sh.getRange(1, 1, 1, headers[0].length).setValues(headers);
  sh.getRange(1, 1, 1, headers[0].length)
    .setBackground('#1a5276').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);

  sh.setRowHeight(1, 36);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);

  const lastRow = sh.getMaxRows();
  sh.getRange(2, 2, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 3, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 11, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 14, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 7, lastRow - 1, 1).setNumberFormat('#,##0.##');
  sh.getRange(2, 8, lastRow - 1, 1).setNumberFormat('"Rp"#,##0');
  sh.getRange(2, 9, lastRow - 1, 1).setNumberFormat('"Rp"#,##0');

  // Lebar kolom ditambah untuk V4 (Kolom 15 & 16)
  const widths = [190, 150, 150, 130, 140, 220, 130, 100, 120, 150, 150, 180, 180, 160, 200, 180];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Belum Diinput', 'Menunggu Dibayar', 'Sudah Cair', 'Ditolak'], true)
    .setAllowInvalid(false).build();
  sh.getRange(2, 10, lastRow - 1, 1).setDataValidation(statusRule);

  sh.getRange(1, 1, Math.min(lastRow, 100), headers[0].length)
    .setBorder(true, true, true, true, true, true, '#d0d7de', SpreadsheetApp.BorderStyle.SOLID);
}

// ==========================================
// SETUP SHEET: MASTERKATEGORI (7 default)
// ==========================================
function _setupSheetMasterKategori(ss) {
  const NAME = 'MasterKategori';
  let sh = ss.getSheetByName(NAME);
  if (!sh) sh = ss.insertSheet(NAME); else sh.clear();

  const headers = [[ 'ID', 'Kategori', 'Sub Kategori', 'Tarif', 'Mode Hitung' ]];
  const data = [
    ['MST-001', 'Transport',            'Sewa Mobil',          250000, 'fixed'],
    ['MST-002', 'Transport',            'Sewa Motor',          100000, 'fixed'],
    ['MST-003', 'Transport',            'KM Motor',              2500, 'per_km'],
    ['MST-004', 'Transport',            'KM Mobil',              3500, 'per_km'],
    ['MST-005', 'Meals',                'Meals',                    0, 'manual'],
    ['MST-006', 'Tiket Bisnis Travel',  'Tiket Bisnis Travel',      0, 'manual'],
    ['MST-007', 'BBM',                  'BBM',                      0, 'manual']
  ];

  sh.getRange(1, 1, 1, headers[0].length).setValues(headers);
  sh.getRange(2, 1, data.length, data[0].length).setValues(data);

  sh.getRange(1, 1, 1, headers[0].length)
    .setBackground('#16a085').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);

  sh.setRowHeight(1, 36);
  sh.setFrozenRows(1);

  sh.getRange(2, 4, sh.getMaxRows() - 1, 1).setNumberFormat('"Rp"#,##0');

  const widths = [80, 180, 200, 110, 110];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  const modeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['fixed', 'per_km', 'manual'], true)
    .setAllowInvalid(false).build();
  sh.getRange(2, 5, sh.getMaxRows() - 1, 1).setDataValidation(modeRule);

  sh.getRange(1, 1, data.length + 1, headers[0].length)
    .setBorder(true, true, true, true, true, true, '#d0d7de', SpreadsheetApp.BorderStyle.SOLID);
}

// ==========================================
// SETUP SHEET: RECYCLEBIN (15 kolom)
// ==========================================
function _setupSheetRecycleBin(ss) {
  const NAME = 'RecycleBin';
  let sh = ss.getSheetByName(NAME);
  if (!sh) sh = ss.insertSheet(NAME); else sh.clear();

  const headers = [[
    'ID', 'Timestamp', 'Tanggal Reimbursement', 'Kategori', 'Sub Kategori',
    'Deskripsi', 'Nilai (KM / Jumlah RP)', 'Tarif', 'Total', 'Status',
    'Tanggal Cair', 'Bukti', 'Catatan', 'Tanggal Update Status', 'Tanggal Dihapus'
  ]];

  sh.getRange(1, 1, 1, headers[0].length).setValues(headers);
  sh.getRange(1, 1, 1, headers[0].length)
    .setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);

  sh.setRowHeight(1, 36);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);

  const lastRow = sh.getMaxRows();
  sh.getRange(2, 2, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 3, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 11, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 14, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 15, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(2, 7, lastRow - 1, 1).setNumberFormat('#,##0.##');
  sh.getRange(2, 8, lastRow - 1, 1).setNumberFormat('"Rp"#,##0');
  sh.getRange(2, 9, lastRow - 1, 1).setNumberFormat('"Rp"#,##0');

  const widths = [190, 150, 150, 130, 140, 220, 130, 100, 120, 150, 150, 180, 180, 160, 160];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  sh.getRange(1, 1, Math.min(lastRow, 100), headers[0].length)
    .setBorder(true, true, true, true, true, true, '#d0d7de', SpreadsheetApp.BorderStyle.SOLID);
}

// ==========================================
// MIGRASI V2 (BASE)
// ==========================================
function migrateV2() {
  const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const ss = propId ? SpreadsheetApp.openById(propId) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) { console.log('❌ Spreadsheet tidak ditemukan.'); return; }

  console.log('🚀 Mulai migrasi V2.0...');

  _migrateAddUpdateStatusColumn_(ss, 'Reimbursement');
  _migrateRecycleBinInsertColumn_(ss);
  _createSheetIfMissing_(ss, 'Status_History',
    ['ID_History', 'ID_Reimbursement', 'Status_Lama', 'Status_Baru', 'Tanggal_Update', 'User'], '#7c3aed');
  _createSheetIfMissing_(ss, 'Search_History',
    ['ID', 'Keyword', 'Filter_JSON', 'Tanggal', 'Jumlah_Hasil'], '#0891b2');
  _createSheetIfMissing_(ss, 'Saved_Search',
    ['ID', 'Nama_Pencarian', 'Filter_JSON', 'Tanggal_Dibuat'], '#0891b2');
  _createSheetIfMissing_(ss, 'Backup_Settings',
    ['Enabled', 'Frekuensi', 'Jam_Backup', 'Zona_Waktu', 'Retention_Hari', 'Folder_Drive_ID', 'Last_Update'], '#0d9488');
  _createSheetIfMissing_(ss, 'Backup_History',
    ['ID', 'Tanggal', 'Jam', 'Nama_File', 'Ukuran', 'Status', 'Lokasi_Drive', 'Keterangan'], '#0d9488');
  _createSheetIfMissing_(ss, 'Restore_History',
    ['ID', 'ID_Backup', 'Tanggal', 'Status', 'Jumlah_Baris_Dipulihkan', 'Keterangan'], '#0d9488');
  _createSheetIfMissing_(ss, 'Setting',
    ['Key', 'Value', 'Keterangan', 'Last_Update'], '#64748b');

  console.log('✅ Migrasi V2.0 selesai.');
}

// ==========================================
// MIGRASI V4 — AUTO RECON + ID RECON (FITUR BARU)
// ==========================================
function migrateV4_AutoRecon() {
  const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const ss = propId ? SpreadsheetApp.openById(propId) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) { console.log('❌ Spreadsheet tidak ditemukan.'); return; }

  console.log('🚀 Memulai Migrasi V4: Auto Recon + ID Recon...');

  // 1. Update Reimbursement (Tambah No Referensi Bank & ID Recon)
  const shReimb = ss.getSheetByName('Reimbursement');
  if (shReimb) {
    const headers = shReimb.getRange(1, 1, 1, shReimb.getLastColumn()).getValues()[0].map(String);
    
    if (headers.indexOf('No Referensi Bank') === -1) {
      const newCol = shReimb.getLastColumn() + 1; 
      shReimb.getRange(1, newCol).setValue('No Referensi Bank')
        .setBackground('#1a5276').setFontColor('#ffffff').setFontWeight('bold')
        .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);
      shReimb.setColumnWidth(newCol, 200);
      console.log('✅ Kolom "No Referensi Bank" ditambahkan di kolom ' + newCol);
    }

    // Cek lagi karena getLastColumn() mungkin sudah berubah
    const headers2 = shReimb.getRange(1, 1, 1, shReimb.getLastColumn()).getValues()[0].map(String);
    if (headers2.indexOf('ID Recon') === -1) {
      const newCol2 = shReimb.getLastColumn() + 1; 
      shReimb.getRange(1, newCol2).setValue('ID Recon')
        .setBackground('#1a5276').setFontColor('#ffffff').setFontWeight('bold')
        .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);
      shReimb.setColumnWidth(newCol2, 180);
      console.log('✅ Kolom "ID Recon" ditambahkan di kolom ' + newCol2);
    }

  } else {
    console.log('⚠️ Sheet "Reimbursement" tidak ditemukan!');
  }

  // 2. Buat / Update Sheet "BankMutations"
  let shMutations = ss.getSheetByName('BankMutations');
  if (!shMutations) {
    // Jika belum ada, buat baru dengan 9 kolom
    shMutations = ss.insertSheet('BankMutations');
    const headers = [[
      'Email ID', 'Tanggal Mutasi', 'Waktu Mutasi', 'Nominal', 
      'No Referensi Bank', 'Status', 'ID Reimbursement', 'Catatan', 'ID Recon'
    ]];
    
    shMutations.getRange(1, 1, 1, headers[0].length).setValues(headers)
      .setBackground('#0d9488').setFontColor('#ffffff').setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);
      
    shMutations.setRowHeight(1, 36);
    shMutations.setFrozenRows(1);
    
    shMutations.setColumnWidth(1, 200); shMutations.setColumnWidth(2, 120); shMutations.setColumnWidth(3, 100);
    shMutations.setColumnWidth(4, 120); shMutations.setColumnWidth(5, 220); shMutations.setColumnWidth(6, 100);
    shMutations.setColumnWidth(7, 200); shMutations.setColumnWidth(8, 250); shMutations.setColumnWidth(9, 180);
    
    shMutations.getRange(2, 4, shMutations.getMaxRows() - 1, 1).setNumberFormat('"Rp"#,##0');
    
    console.log('✅ Sheet "BankMutations" berhasil dibuat.');
  } else {
    // Jika sudah ada, cek apakah kolom ID Recon sudah ada
    const headers = shMutations.getRange(1, 1, 1, shMutations.getLastColumn()).getValues()[0].map(String);
    if (headers.indexOf('ID Recon') === -1) {
      const newCol = shMutations.getLastColumn() + 1;
      shMutations.getRange(1, newCol).setValue('ID Recon')
        .setBackground('#0d9488').setFontColor('#ffffff').setFontWeight('bold')
        .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);
      shMutations.setColumnWidth(newCol, 180);
      console.log('✅ Kolom "ID Recon" ditambahkan ke BankMutations di kolom ' + newCol);
    } else {
      console.log('ℹ️ Sheet "BankMutations" sudah lengkap.');
    }
  }

  console.log('🎉 Migrasi V4 Selesai!');
  
  // Pasang trigger email otomatis saat migrasi
  try { setEmailTriggers(); } catch (e) { console.log('Warning trigger: ' + e.message); }
  
  return { ok: true, message: 'Migrasi V4 & Trigger Email Berhasil.' };
}

// ==========================================
// MIGRASI HELPER (Reimb)
// ==========================================
function _migrateAddUpdateStatusColumn_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh) { console.log('⚠️ Sheet "' + sheetName + '" tidak ada, skip.'); return; }

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  if (headers.indexOf('Tanggal Update Status') !== -1) {
    console.log('ℹ️ "' + sheetName + '": kolom Tanggal Update Status sudah ada.');
    return;
  }

  const newCol = sh.getLastColumn() + 1;
  sh.getRange(1, newCol).setValue('Tanggal Update Status')
    .setBackground('#1a5276').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);

  const lastRow = Math.max(sh.getLastRow(), 2);
  sh.getRange(2, newCol, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.setColumnWidth(newCol, 160);
}

function _migrateRecycleBinInsertColumn_(ss) {
  const sh = ss.getSheetByName('RecycleBin');
  if (!sh) { console.log('⚠️ Sheet "RecycleBin" tidak ada, skip.'); return; }

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  if (headers.indexOf('Tanggal Update Status') !== -1) return;

  if (sh.getLastColumn() >= 14 && headers[13] === 'Tanggal Dihapus') {
    sh.insertColumnBefore(14);
    sh.getRange(1, 14).setValue('Tanggal Update Status')
      .setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);

    const lastRow = Math.max(sh.getLastRow(), 2);
    sh.getRange(2, 14, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.setColumnWidth(14, 160);
  }
}

function _createSheetIfMissing_(ss, name, headers, headerColor) {
  let sh = ss.getSheetByName(name);
  if (sh) {
    if (sh.getLastRow() === 0 || sh.getRange(1, 1).getValue() === '') {
      _writeHeader_(sh, headers, headerColor);
    }
    return;
  }
  sh = ss.insertSheet(name);
  _writeHeader_(sh, headers, headerColor);
}

function _writeHeader_(sh, headers, color) {
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(color || '#1a5276').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);
  sh.setRowHeight(1, 36);
  sh.setFrozenRows(1);
}

// ==========================================
// SETUP BACKUP (T2a)
// ==========================================
function setupBackup() {
  const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const ss = propId ? SpreadsheetApp.openById(propId) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) { console.log('❌ Spreadsheet tidak ditemukan.'); return; }

  _createSheetIfMissing_(ss, 'Backup_Settings',
    ['Enabled', 'Frekuensi', 'Jam_Backup', 'Zona_Waktu', 'Retention_Hari', 'Folder_Drive_ID', 'Last_Update'], '#0d9488');
  _createSheetIfMissing_(ss, 'Backup_History',
    ['ID', 'Tanggal', 'Jam', 'Nama_File', 'Ukuran', 'Status', 'Lokasi_Drive', 'Keterangan'], '#0d9488');

  const folderName = 'Backup Reimbursement';
  let folder;
  const it = DriveApp.getFoldersByName(folderName);
  if (it.hasNext()) folder = it.next();
  else { folder = DriveApp.createFolder(folderName); console.log('✅ Folder Drive dibuat: ' + folderName); }

  console.log('📁 Folder backup: ' + folder.getUrl());
  console.log('✅ Setup backup selesai.');
  return { ok: true, folderUrl: folder.getUrl() };
}

/*** ==========================================
 * BAGIAN: BILL CUSTOM POS — SETUP & MIGRATION
 * ========================================== */
const POS_DB_DEFS = [
  { name: 'PosSettings', headers: ['Key', 'Value'], color: '#1a5276', widths: [220, 400], dateCols: [], currencyCols: [] },
  {
    name: 'PosTransactions',
    headers: ['Invoice', 'Tanggal', 'Store', 'Kasir', 'Pelanggan', 'Meja', 'Tipe', 'Subtotal', 'Diskon', 'ServicePct', 'ServiceAmt', 'TaxPct', 'TaxAmt', 'RoundingAmt', 'Total', 'Bayar', 'Kembali', 'Metode', 'Template', 'Width', 'ItemsJSON', 'SavedAt'],
    color: '#16a085', widths: [160, 140, 180, 100, 120, 100, 100, 100, 90, 90, 100, 80, 100, 100, 120, 120, 100, 100, 100, 60, 320, 150],
    dateCols: [22], currencyCols: [8, 9, 11, 13, 14, 15, 16, 17]
  },
  { name: 'PosDetail', headers: ['Invoice', 'NamaItem', 'Qty', 'Harga', 'Subtotal'], color: '#16a085', widths: [160, 220, 60, 100, 110], dateCols: [], currencyCols: [4, 5] },
  { name: 'PosMenu', headers: ['ID', 'Nama', 'Harga', 'Kategori', 'Deskripsi', 'CreatedAt'], color: '#7c3aed', widths: [60, 220, 100, 120, 240, 160], dateCols: [6], currencyCols: [3] }
];

function setupPosDatabase() {
  const ss = getSS_();
  let created = [];
  POS_DB_DEFS.forEach(def => {
    const exists = ss.getSheetByName(def.name);
    if (exists) return;
    _createPosSheet_(ss, def);
    created.push(def.name);
  });
  return { ok: true, created: created, url: ss.getUrl() };
}

function migratePosDatabase() {
  const ss = getSS_();
  POS_DB_DEFS.forEach(def => {
    const sh = ss.getSheetByName(def.name);
    if (!sh) {
      _createPosSheet_(ss, def);
      return;
    }
    const firstCell = sh.getRange(1, 1).getValue();
    if (!firstCell || sh.getLastColumn() === 0) {
      _writePosHeaders_(sh, def);
    }
  });
  return { ok: true, url: ss.getUrl() };
}

function checkPosDatabaseStatus() {
  const ss = getSS_();
  const results = POS_DB_DEFS.map(def => {
    const sh = ss.getSheetByName(def.name);
    if (!sh) return { name: def.name, exists: false, status: '❌ BELUM ADA' };
    return { name: def.name, exists: true, rows: Math.max(0, sh.getLastRow() - 1), status: '✅ OK' };
  });
  const text = results.map(r => r.status + '  ' + r.name).join('\n');
  try { SpreadsheetApp.getUi().alert('📊 STATUS DATABASE POS\n\n' + text); } catch (e) {}
  return { ok: true, results: results };
}

function _createPosSheet_(ss, def) {
  const sh = ss.insertSheet(def.name);
  _writePosHeaders_(sh, def);
  return sh;
}

function _writePosHeaders_(sh, def) {
  sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers])
    .setBackground(def.color).setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(10);
  sh.setRowHeight(1, 36);
  sh.setFrozenRows(1);
  if (def.widths) def.widths.forEach((w, i) => { if (i < def.headers.length) sh.setColumnWidth(i + 1, w); });
  const lastRow = Math.max(sh.getMaxRows(), 2);
  if (def.dateCols) def.dateCols.forEach(col => { if (col >= 1 && col <= def.headers.length) sh.getRange(2, col, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss'); });
  if (def.currencyCols) def.currencyCols.forEach(col => { if (col >= 1 && col <= def.headers.length) sh.getRange(2, col, lastRow - 1, 1).setNumberFormat('"Rp"#,##0'); });
}

// Helper untuk migrasi V2 ke atas (jika belum ada)
function getSS_() {
  const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (propId) {
    try { return SpreadsheetApp.openById(propId); } catch (e) {}
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

// ==========================================
// SETUP TRIGGER EMAIL OTOMATIS (AUTO RECON)
// ==========================================
function setEmailTriggers() {
  try {
    // Hapus trigger lama agar tidak menumpuk (jika ada)
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() === 'fetchBankEmails') {
        ScriptApp.deleteTrigger(t);
      }
    });

    const createTrigger = (day, hour) => {
      ScriptApp.newTrigger('fetchBankEmails')
        .timeBased()
        .onWeekDay(day)
        .atHour(hour)
        .inTimezone('Asia/Jakarta')
        .create();
    };

    // Jadwal: Rabu jam 23:00, Kamis jam 02:00, 09:00, 12:00
    createTrigger(ScriptApp.WeekDay.WEDNESDAY, 23);
    createTrigger(ScriptApp.WeekDay.THURSDAY, 2);
    createTrigger(ScriptApp.WeekDay.THURSDAY, 9);
    createTrigger(ScriptApp.WeekDay.THURSDAY, 12);

    console.log('✅ Trigger Auto-Cek Email berhasil dipasang.');
    return { ok: true, message: 'Trigger email berhasil dipasang.' };
  } catch (e) {
    console.error('❌ Gagal memasang trigger: ' + e.message);
    return { ok: false, message: e.message };
  }
}