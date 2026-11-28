/*** ==========================================
 * FILE: Code.gs — Reimbursement + Bill Custom POS + Auto Recon
 * VERSI: 4.0.1
 * 
 * 📝 CHANGE LOG / RIWAYAT PEMBARUAN:
 * ---------------------------------------------------------
 * [V4.0.1] - 15 Nov 2026
 * - ADDED: Integrasi Auto-Recon Email Permata Bank (Parser Regex).
 * - ADDED: Fitur Manual Recon (Sambungkan mutasi ke Reimbursement).
 * - ADDED: ID Recon (Batch ID) untuk melacak pencairan borongan.
 * - ADDED: Fitur Rollback / Undo (Batalkan cair & kembalikan ke Exception).
 * - ADDED: Fitur Ignore (Abaikan mutasi bank yang tidak valid).
 * - ADDED: Fungsi getBankMutationHistory untuk Tab Riwayat.
 * - FIXED: Bug pembacaan nominal (730,500.00 -> 730500).
 * - FIXED: Bug format tanggal (Date Object vs String).
 * - CHANGED: Penyesuaian index kolom (15 & 16) pada fungsi CRUD.
 * ---------------------------------------------------------
 * [V3.0.0] - Sebelumnya
 * - Integrasi modul POS, Backup & Restore, Dashboard, Master.
 * ========================================== */

const STATUS_DRAFT = 'Belum Diinput';
const STATUS_PENDING = 'Menunggu Dibayar';
const STATUS_CAIR = 'Sudah Cair';
const STATUS_REJECT = 'Ditolak';

// ✅ FUNGSI GET SS YANG AMAN
function getSS_() {
  const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (propId) {
    try {
      return SpreadsheetApp.openById(propId);
    } catch (e) {
      console.warn('⚠️ SPREADSHEET_ID tidak valid, beralih ke Active Spreadsheet.', e);
    }
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getSheetReimb_()  { return getSS_().getSheetByName('Reimbursement'); }
function getSheetMaster_() { return getSS_().getSheetByName('MasterKategori'); }
function getSheetRecycleBin_() { return getSS_().getSheetByName('RecycleBin'); }
function getSheetBankMutations_() { return getSS_().getSheetByName('BankMutations'); }

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Tracker Reimbursement')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==========================================
// ⚡ BUNDLE INITIAL LOAD
// ==========================================
function getInitialAppData(startDate, endDate) {
  try {
    const master = getMasterKategori();
    const dash = getDashboardData(startDate, endDate, []);
    const table = getTableData(1, 20, startDate, endDate, 'timestamp', '');
    const backup = getBackupSettings();
    return {
      ok: true, master: master, dash: dash, table: table, backup: backup
    };
  } catch (e) {
    return { ok: false, message: e.message };
  }
}

// ==========================================
// REIMBURSEMENT LOGIC
// ==========================================
function getMasterKategori() {
  const data = getSheetMaster_().getDataRange().getValues();
  return data.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]).trim(), kategori: String(r[1]).trim(), sub: String(r[2]).trim(),
    tarif: Number(r[3]) || 0, mode: String(r[4]).trim()
  }));
}

function generateMasterID() {
  const sh = getSheetMaster_();
  const lastRow = sh.getLastRow();
  let counter = 1;
  if (lastRow > 1) {
    const lastId = sh.getRange(lastRow, 1).getValue();
    if (lastId && String(lastId).includes('-')) {
      const parts = String(lastId).split('-');
      if (parts.length === 2) counter = Number(parts[1]) + 1;
    } else counter = lastRow;
  }
  return `MST-${String(counter).padStart(3, '0')}`;
}

function addMasterKategori(data) {
  try {
    const sh = getSheetMaster_();
    const values = sh.getDataRange().getValues();
    if (data.id) {
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]).trim() === data.id) {
          sh.getRange(i + 1, 2).setValue(data.kategori.trim());
          sh.getRange(i + 1, 3).setValue(data.sub.trim());
          sh.getRange(i + 1, 4).setValue(Number(data.tarif));
          sh.getRange(i + 1, 5).setValue(data.mode);
          return { ok: true, message: 'Master data berhasil diperbarui.' };
        }
      }
      return { ok: false, message: 'ID Master tidak ditemukan.' };
    } else {
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][1]).trim().toLowerCase() === data.kategori.trim().toLowerCase() && String(values[i][2]).trim().toLowerCase() === data.sub.trim().toLowerCase()) {
          sh.getRange(i + 1, 2).setValue(data.kategori.trim());
          sh.getRange(i + 1, 3).setValue(data.sub.trim());
          sh.getRange(i + 1, 4).setValue(Number(data.tarif));
          sh.getRange(i + 1, 5).setValue(data.mode);
          return { ok: true, message: 'Master data diperbarui (duplikat dicegah).' };
        }
      }
      sh.appendRow([generateMasterID(), data.kategori.trim(), data.sub.trim(), Number(data.tarif), data.mode]);
      return { ok: true, message: 'Master data baru berhasil ditambahkan.' };
    }
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function deleteMasterKategori(id) {
  try {
    const sh = getSheetMaster_();
    const values = sh.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === id) { sh.deleteRow(i + 1); return { ok: true, message: 'Master data berhasil dihapus.' }; }
    }
    return { ok: false, message: 'Data tidak ditemukan.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function generateID() {
  const d = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
  const sh = getSheetReimb_();
  const lastRow = sh.getLastRow();
  let counter = 1;
  if (lastRow > 1) {
    const lastId = sh.getRange(lastRow, 1).getValue();
    if (lastId && String(lastId).includes('-')) {
      const parts = String(lastId).split('-');
      if (parts.length === 3) counter = Number(parts[2]) + 1;
      else counter = lastRow;
    } else counter = lastRow;
  }
  return `REIM-${d}-${String(counter).padStart(4, '0')}`;
}

// ✅ FUNGSI BARU V4: Generate Batch ID untuk Recon
function generateReconID() {
  return 'RCN-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd-HHmmss');
}

function saveReimbursement(payload) {
  try {
    if (!payload.kategori || !payload.tanggalReimb) return { ok: false, message: 'Data wajib belum lengkap.' };
    const now = new Date();
    let total = 0;
    if (payload.mode === 'per_km') total = payload.nilai * payload.tarif;
    else if (payload.mode === 'fixed') total = payload.tarif;
    else total = payload.nilai;
    // V4: 16 Kolom (Tambahan '' untuk ID Recon)
    getSheetReimb_().appendRow([
      generateID(), now, new Date(payload.tanggalReimb), payload.kategori, payload.sub || '',
      payload.deskripsi || '', Number(payload.nilai || 0), Number(payload.tarif || 0), total,
      STATUS_DRAFT, '', payload.bukti || '', payload.catatan || '', '', '', ''
    ]);
    return { ok: true, message: 'Data tersimpan (Draft).', total: total };
  } catch (e) { return { ok: false, message: 'Gagal simpan: ' + e.message }; }
}

function getReimbursementList() {
  const rows = getSheetReimb_().getDataRange().getValues().slice(1);
  return rows.filter(r => r[0]).map(r => ({
    id: r[0],
    timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[1] || ''),
    tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
    kategori: r[3], sub: r[4], deskripsi: r[5], nilai: Number(r[6]) || 0, tarif: Number(r[7]) || 0, total: Number(r[8]) || 0,
    status: r[9],
    tglCair: r[10] instanceof Date ? Utilities.formatDate(r[10], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[10] || ''),
    bukti: r[11] || '', catatan: r[12] || '',
    noReferensiBank: r[14] || '',
    idRecon: r[15] || '' // V4: Baca kolom ke-16
  }));
}

function updateReimbursementStatus(id, newStatus) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const sh = getSheetReimb_();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        const statusLama = data[i][9];
        sh.getRange(i + 1, 10).setValue(newStatus);
        sh.getRange(i + 1, 14).setValue(new Date());
        if (newStatus === STATUS_CAIR) sh.getRange(i + 1, 11).setValue(new Date());
        else sh.getRange(i + 1, 11).setValue('');
        _logStatusChange_(id, statusLama, newStatus);
        return { ok: true, message: `Status berhasil diubah menjadi ${newStatus}.` };
      }
    }
    return { ok: false, message: 'ID tidak ditemukan.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
  finally { try { lock.releaseLock(); } catch (_) {} }
}

function deleteReimbursement(id) {
  try {
    const sh = getSheetReimb_();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        if (data[i][9] === STATUS_REJECT) return { ok: false, message: 'Data berstatus Ditolak tidak dapat dihapus.' };
        // V4: Ambil 15 kolom untuk RecycleBin
        let rowData = data[i].slice(0, 15); rowData.push(new Date());
        getSheetRecycleBin_().appendRow(rowData);
        sh.deleteRow(i + 1);
        return { ok: true, message: 'Data dipindahkan ke Recycle Bin.' };
      }
    }
    return { ok: false, message: 'ID tidak ditemukan.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function getRecycleBinList() {
  const rows = getSheetRecycleBin_().getDataRange().getValues().slice(1);
  return rows.filter(r => r[0]).map(r => ({
    id: r[0],
    timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[1] || ''),
    tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
    kategori: r[3], sub: r[4], deskripsi: r[5], nilai: Number(r[6]) || 0, tarif: Number(r[7]) || 0, total: Number(r[8]) || 0,
    status: r[9],
    tglCair: r[10] instanceof Date ? Utilities.formatDate(r[10], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[10] || ''),
    bukti: r[11] || '', catatan: r[12] || '',
    tglUpdateStatus: r[13] instanceof Date ? Utilities.formatDate(r[13], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[13] || ''),
    tglHapus: r[14] instanceof Date ? Utilities.formatDate(r[14], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[14] || '')
  }));
}

function restoreReimbursement(id) {
  try {
    const shBin = getSheetRecycleBin_();
    const data = shBin.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        let rowData = data[i].slice(0, 15);
        getSheetReimb_().appendRow(rowData);
        shBin.deleteRow(i + 1);
        return { ok: true, message: 'Data berhasil dipulihkan.' };
      }
    }
    return { ok: false, message: 'ID tidak ditemukan di Recycle Bin.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function permanentDeleteReimbursement(id) {
  try {
    const sh = getSheetRecycleBin_();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) { sh.deleteRow(i + 1); return { ok: true, message: 'Data dihapus permanen.' }; }
    }
    return { ok: false, message: 'ID tidak ditemukan.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function updateReimbursement(id, payload) {
  try {
    const sh = getSheetReimb_(); const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        let total = 0;
        if (payload.mode === 'per_km') total = payload.nilai * payload.tarif;
        else if (payload.mode === 'fixed') total = payload.tarif;
        else total = payload.nilai;
        sh.getRange(i + 1, 3).setValue(new Date(payload.tanggalReimb));
        sh.getRange(i + 1, 4).setValue(payload.kategori);
        sh.getRange(i + 1, 5).setValue(payload.sub);
        sh.getRange(i + 1, 6).setValue(payload.deskripsi);
        sh.getRange(i + 1, 7).setValue(payload.nilai);
        sh.getRange(i + 1, 8).setValue(payload.tarif);
        sh.getRange(i + 1, 9).setValue(total);
        sh.getRange(i + 1, 12).setValue(payload.bukti || '');
        sh.getRange(i + 1, 13).setValue(payload.catatan || '');
        return { ok: true, message: 'Data berhasil diupdate.', total: total };
      }
    }
    return { ok: false, message: 'ID tidak ditemukan.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function processBulkAction(ids, action) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(60000);
    const sh = getSheetReimb_(); const data = sh.getDataRange().getValues();
    let count = 0; const now = new Date();
    if (action === 'delete') {
      const shBin = getSheetRecycleBin_();
      for (let i = data.length - 1; i >= 1; i--) {
        if (ids.includes(data[i][0])) {
          if (data[i][9] === STATUS_REJECT) continue;
          let rowData = data[i].slice(0, 15); rowData.push(now);
          shBin.appendRow(rowData); sh.deleteRow(i + 1); count++;
        }
      }
    } else {
      let statusVal = ''; if (action === 'pending') statusVal = STATUS_PENDING;
      if (action === 'cair') statusVal = STATUS_CAIR; if (action === 'reject') statusVal = STATUS_REJECT;
      for (let i = 1; i < data.length; i++) {
        if (ids.includes(data[i][0])) {
          const statusLama = data[i][9];
          if (statusLama === STATUS_CAIR || statusLama === STATUS_REJECT) continue;
          sh.getRange(i + 1, 10).setValue(statusVal); sh.getRange(i + 1, 14).setValue(now);
          if (action === 'cair') sh.getRange(i + 1, 11).setValue(now); else sh.getRange(i + 1, 11).setValue('');
          _logStatusChange_(data[i][0], statusLama, statusVal); count++;
        }
      }
    }
    return { ok: true, message: `${count} data berhasil diproses.` };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
  finally { try { lock.releaseLock(); } catch (_) {} }
}

function processExcelUpload(dataArray) {
  try {
    const sh = getSheetReimb_(); const masterData = getMasterKategori();
    let count = 0; let errors = [];
    for (let i = 0; i < dataArray.length; i++) {
      const row = dataArray[i];
      if (!row['Tanggal'] || !row['Kategori'] || !row['Nilai']) { errors.push(`Baris ${i + 1}: Tanggal, Kategori, dan Nilai wajib diisi.`); continue; }
      const tgl = String(row['Tanggal']).trim(); const kat = String(row['Kategori']).trim();
      const sub = row['Sub Kategori'] ? String(row['Sub Kategori']).trim() : '';
      const desk = row['Deskripsi'] ? String(row['Deskripsi']).trim() : '';
      const nilai = Number(row['Nilai']) || 0;
      let m;
      if (kat === 'Transport') m = masterData.find(x => x.kategori === kat && x.sub === sub); else m = masterData.find(x => x.kategori === kat);
      if (!m) { errors.push(`Baris ${i + 1}: Kategori tidak ditemukan.`); continue; }
      let total = 0; let finalNilai = nilai;
      if (m.mode === 'per_km') total = nilai * m.tarif;
      else if (m.mode === 'fixed') { total = m.tarif; finalNilai = m.tarif; } else total = nilai;
      let tglObj = new Date(tgl);
      if (isNaN(tglObj.getTime())) { errors.push(`Baris ${i + 1}: Format tanggal tidak valid.`); continue; }
      // V4: 16 Kolom
      sh.appendRow([generateID(), new Date(), tglObj, kat, kat === 'Transport' ? sub : kat, desk, finalNilai, m.tarif, total, STATUS_DRAFT, '', '', 'Import Excel', '', '', '']);
      count++;
    }
    return { ok: true, message: `Berhasil mengimport ${count} data.`, errors: errors };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message, errors: [] }; }
}

function getTableData(page, pageSize, startDate, endDate, filterType, filterStatus) {
  try {
    const rows = getSheetReimb_().getDataRange().getValues().slice(1).filter(r => r[0]);
    let data = rows.map(r => ({
      id: r[0], timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[1] || ''),
      tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
      kategori: r[3], sub: r[4], deskripsi: r[5], nilai: Number(r[6]) || 0, tarif: Number(r[7]) || 0, total: Number(r[8]) || 0,
      status: r[9], tglCair: r[10] instanceof Date ? Utilities.formatDate(r[10], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[10] || ''),
      bukti: r[11] || '', catatan: r[12] || '', noReferensiBank: r[14] || '', idRecon: r[15] || ''
    }));
    if (startDate && endDate) {
      data = data.filter(r => { let rowDate = filterType === 'tglReimb' ? r.tglReimb : (r.timestamp ? r.timestamp.split(' ')[0] : ''); return rowDate >= startDate && rowDate <= endDate; });
    }
    if (filterStatus) data = data.filter(r => r.status === filterStatus);
    data.sort((a, b) => { let valA = filterType === 'tglReimb' ? a.tglReimb : a.timestamp; let valB = filterType === 'tglReimb' ? b.tglReimb : b.timestamp; return valA > valB ? -1 : valA < valB ? 1 : 0; });
    const totalRows = data.length; const totalPages = Math.ceil(totalRows / pageSize) || 1;
    const startIndex = (page - 1) * pageSize; const paginatedData = data.slice(startIndex, startIndex + pageSize);
    let pageTotal = 0; paginatedData.forEach(r => pageTotal += r.total);
    let grandTotal = 0; data.forEach(r => grandTotal += r.total);
    return { ok: true, data: paginatedData, totalRows: totalRows, totalPages: totalPages, pageTotal: pageTotal, grandTotal: grandTotal };
  } catch (e) { return { ok: false, message: e.message }; }
}

function getDashboardData(startDate, endDate, selectedStatuses) {
  try {
    const rows = getSheetReimb_().getDataRange().getValues().slice(1).filter(r => r[0]);
    let allRawData = rows.map(r => ({
      id: r[0], tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
      kategori: r[3], sub: r[4], total: Number(r[8]) || 0, status: r[9],
      timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[1] || '')
    }));
    let data = allRawData;
    if (startDate && endDate) data = data.filter(r => r.tglReimb >= startDate && r.tglReimb <= endDate);
    if (selectedStatuses && selectedStatuses.length > 0) data = data.filter(r => selectedStatuses.includes(r.status));
    let kpi = { total: 0, draft: 0, pending: 0, cair: 0, tolak: 0, count: 0 };
    let distKategori = {}; let distSub = {};
    let trend = { "Jan": 0, "Feb": 0, "Mar": 0, "Apr": 0, "Mei": 0, "Jun": 0, "Jul": 0, "Ags": 0, "Sep": 0, "Okt": 0, "Nov": 0, "Des": 0 };
    data.forEach(r => {
      kpi.total += r.total; kpi.count++;
      if(r.status === 'Belum Diinput') kpi.draft += r.total; if(r.status === 'Menunggu Dibayar') kpi.pending += r.total;
      if(r.status === 'Sudah Cair') kpi.cair += r.total; if(r.status === 'Ditolak') kpi.tolak += r.total;
      if (!distKategori[r.kategori]) distKategori[r.kategori] = 0; distKategori[r.kategori] += r.total;
      let subLabel = r.sub || r.kategori;
      if (!distSub[subLabel]) distSub[subLabel] = 0; distSub[subLabel] += r.total;
      if (r.tglReimb) {
        let d = new Date(r.tglReimb); let m = ["Jan","Feb","Mar","Apr","Mei","Jun","Jul","Ags","Sep","Okt","Nov","Des"][d.getMonth()];
        if (trend[m] !== undefined) trend[m] += r.total;
      }
    });
    let sortedData = [...data].sort((a, b) => b.timestamp > a.timestamp ? 1 : -1);
    let recent = sortedData.slice(0, 5); let logData = [...allRawData].sort((a,b) => b.timestamp > a.timestamp ? 1 : -1).slice(0, 4);
    let allTime = { total: 0, draft: 0, pending: 0, cair: 0, tolak: 0, count: 0, countDraft: 0, countPending: 0 };
    allRawData.forEach(r => {
      allTime.total += r.total; allTime.count++;
      if(r.status === 'Belum Diinput') { allTime.draft += r.total; allTime.countDraft++; }
      if(r.status === 'Menunggu Dibayar') { allTime.pending += r.total; allTime.countPending++; }
      if(r.status === 'Sudah Cair') allTime.cair += r.total; if(r.status === 'Ditolak') allTime.tolak += r.total;
    });
    return { ok: true, kpi, distKategori, distSub, trend, recent, logData, allTime };
  } catch (e) { return { ok: false, message: e.message }; }
}

function getAllFilteredIds(startDate, endDate, filterType, filterStatus) {
  try {
    const rows = getSheetReimb_().getDataRange().getValues().slice(1).filter(r => r[0]);
    let data = rows.map(r => ({
      id: r[0], status: r[9], tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
      timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(r[1] || '')
    }));
    if (startDate && endDate) data = data.filter(r => { let rowDate = filterType === 'tglReimb' ? r.tglReimb : (r.timestamp ? r.timestamp.split(' ')[0] : ''); return rowDate >= startDate && rowDate <= endDate; });
    if (filterStatus) data = data.filter(r => r.status === filterStatus);
    return { ok: true, ids: data.map(r => r.id) };
  } catch (e) { return { ok: false, message: e.message }; }
}

function getOrCreateFolder() {
  const folderName = 'Bukti Reimbursement'; const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next(); return DriveApp.createFolder(folderName);
}

function uploadFileToDrive(base64Data, fileName, mimeType) {
  try {
    const folder = getOrCreateFolder(); const splitBase64 = base64Data.split(',');
    const decoded = Utilities.base64Decode(splitBase64[1]); const blob = Utilities.newBlob(decoded, mimeType, fileName);
    const file = folder.createFile(blob); file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { ok: true, url: file.getUrl() };
  } catch (e) { return { ok: false, message: e.message }; }
}

function getSheetStatusHistory_() { return getSS_().getSheetByName('Status_History'); }
function getSheetSearchHistory_() { return getSS_().getSheetByName('Search_History'); }
function getSheetSavedSearch_()   { return getSS_().getSheetByName('Saved_Search'); }
function getSheetBackupSettings_(){ return getSS_().getSheetByName('Backup_Settings'); }
function getSheetBackupHistory_() { return getSS_().getSheetByName('Backup_History'); }
function getSheetRestoreHistory_(){ return getSS_().getSheetByName('Restore_History'); }
function getSheetSetting_()       { return getSS_().getSheetByName('Setting'); }

function _generateHistoryId_(prefix) { return (prefix || 'HIST') + '-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 1000); }

function _logStatusChange_(id, statusLama, statusBaru) {
  try {
    const sh = getSheetStatusHistory_(); if (!sh) return;
    sh.appendRow([_generateHistoryId_('SH'), id, statusLama || '', statusBaru || '', new Date(), Session.getActiveUser().getEmail() || 'system']);
  } catch (e) { console.log('Error _logStatusChange_: ' + e.message); }
}

const BACKUP_FOLDER_NAME = 'Backup Reimbursement';
const BACKUP_TRIGGER_FN = 'performScheduledBackup';
const BACKUP_DEFAULT_SETTINGS = { Enabled: false, Frekuensi: 'harian', Jam_Backup: 2, Zona_Waktu: 'Asia/Jakarta', Retention_Hari: 90, Folder_Drive_ID: '' };

function getBackupSettings() {
  try {
    const sh = getSheetBackupSettings_(); if (!sh) return { ok: false, message: 'Sheet Backup_Settings tidak ditemukan.' };
    if (sh.getLastRow() < 2) { _writeBackupSettings_(BACKUP_DEFAULT_SETTINGS); return { ok: true, settings: { ...BACKUP_DEFAULT_SETTINGS } }; }
    const row = sh.getRange(2, 1, 1, 7).getValues()[0];
    return {
      ok: true,
      settings: {
        Enabled: String(row[0]).toLowerCase() === 'true', Frekuensi: String(row[1] || 'harian'),
        Jam_Backup: Number(row[2] || 2), Zona_Waktu: String(row[3] || 'Asia/Jakarta'),
        Retention_Hari: Number(row[4] || 90), Folder_Drive_ID: String(row[5] || ''),
        Last_Update: row[6] instanceof Date ? Utilities.formatDate(row[6], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') : String(row[6] || '')
      }
    };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function saveBackupSettings(payload) {
  try {
    if (!payload) return { ok: false, message: 'Payload kosong.' };
    const freq = String(payload.Frekuensi || '').toLowerCase();
    if (!['harian', 'mingguan', 'bulanan'].includes(freq)) return { ok: false, message: 'Frekuensi harus: harian / mingguan / bulanan.' };
    const jam = Number(payload.Jam_Backup);
    if (isNaN(jam) || jam < 0 || jam > 23) return { ok: false, message: 'Jam backup harus 0–23.' };
    const retention = Number(payload.Retention_Hari);
    if (![30, 60, 90, 180, 365].includes(retention)) return { ok: false, message: 'Retention tidak valid.' };
    const settings = { Enabled: !!payload.Enabled, Frekuensi: freq, Jam_Backup: jam, Zona_Waktu: 'Asia/Jakarta', Retention_Hari: retention, Folder_Drive_ID: String(payload.Folder_Drive_ID || '').trim() };
    _writeBackupSettings_(settings);
    if (settings.Enabled) _setupBackupTriggerInternal_(settings); else _removeBackupTriggerInternal_();
    return { ok: true, message: 'Pengaturan backup tersimpan.' };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function _writeBackupSettings_(s) {
  const sh = getSheetBackupSettings_(); if (!sh) throw new Error('Sheet Backup_Settings tidak ditemukan.');
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  sh.appendRow([s.Enabled ? 'TRUE' : 'FALSE', s.Frekuensi, s.Jam_Backup, s.Zona_Waktu, s.Retention_Hari, s.Folder_Drive_ID || '', new Date()]);
}

function _getOrCreateBackupFolder_() {
  const s = getBackupSettings(); const customId = s.ok && s.settings.Folder_Drive_ID ? s.settings.Folder_Drive_ID : '';
  if (customId) { try { return DriveApp.getFolderById(customId); } catch (e) { console.log('Folder custom fallback: ' + e.message); } }
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME); if (it.hasNext()) return it.next(); return DriveApp.createFolder(BACKUP_FOLDER_NAME);
}

function createBackupNow(source) {
  const startTime = new Date(); 
  const id = 'BK-' + Utilities.formatDate(startTime, 'Asia/Jakarta', 'yyyyMMdd-HHmmss'); 
  const timeStr = Utilities.formatDate(startTime, 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
  
  try {
    const ss = getSS_(); 
    const folder = _getOrCreateBackupFolder_(); 
    const fileName = 'DB_Reimbursement_' + timeStr;
    const copiedFile = DriveApp.getFileById(ss.getId()).makeCopy(fileName, folder);
    
      // ✅ TRIK UKURAN: Menyesuaikan dengan tampilan Google Drive (+9 KB metadata)
    let sizeKb = 0; 
    try { 
      const csvBlob = DriveApp.getFileById(copiedFile.getId()).getAs(MimeType.CSV); 
      let csvKb = Math.round(csvBlob.getBytes().length / 1024);
      
      // Google Drive selalu menambahkan sekitar 9-10 KB untuk metadata.
      // Kita tiru trik ini agar angka di aplikasi sama dengan di Drive.
      sizeKb = csvKb + 9;
      if (sizeKb < 10) sizeKb = 10; 
    } catch (err) {
      sizeKb = 10; 
    }
    
    const ukuranFinal = sizeKb >= 1024 ? (sizeKb / 1024).toFixed(2) + ' MB' : sizeKb + ' KB';
    
    let verified = false; 
    try { 
      const copySS = SpreadsheetApp.openById(copiedFile.getId()); 
      verified = copySS.getSheets().length > 0; 
    } catch (verifyErr) { 
      verified = false; 
    }
    
    let zipMsg = ''; 
    try { 
      zipMsg = _zipBuktiFilesToBackup_(folder, timeStr); 
    } catch (zipErr) { 
      zipMsg = ' (Gagal backup file bukti)'; 
    }
    
    _writeBackupHistory_({ 
      ID: id, 
      Tanggal: Utilities.formatDate(startTime, 'Asia/Jakarta', 'yyyy-MM-dd'), 
      Jam: Utilities.formatDate(startTime, 'Asia/Jakarta', 'HH:mm:ss'), 
      Nama_File: fileName, 
      Ukuran: ukuranFinal, 
      Status: verified ? 'Berhasil' : 'Gagal verifikasi', 
      Lokasi_Drive: copiedFile.getUrl(), 
      Keterangan: (source || 'Manual') + (verified ? '' : ' — gagal verifikasi') + zipMsg 
    });
    
    _cleanupOldBackups_();
    return { ok: verified, message: verified ? 'Backup Sukses.' : 'Backup dibuat tapi gagal verifikasi.', fileId: copiedFile.getId(), fileName: fileName, url: copiedFile.getUrl() };
  } catch (e) {
    try { 
      _writeBackupHistory_({ 
        ID: id, 
        Tanggal: Utilities.formatDate(startTime, 'Asia/Jakarta', 'yyyy-MM-dd'), 
        Jam: Utilities.formatDate(startTime, 'Asia/Jakarta', 'HH:mm:ss'), 
        Nama_File: '-', 
        Ukuran: '-', 
        Status: 'Gagal', 
        Lokasi_Drive: '-', 
        Keterangan: (source || 'Manual') + ' — Error: ' + e.message 
      }); 
    } catch (_) {} 
    return { ok: false, message: 'Error backup: ' + e.message };
  }
}

function _zipBuktiFilesToBackup_(backupFolder, timeStr) {
  const it = DriveApp.getFoldersByName('Bukti Reimbursement'); if (!it.hasNext()) return ' (Folder bukti kosong)';
  const buktiFolder = it.next(); const files = buktiFolder.getFiles(); let blobs = [];
  while (files.hasNext()) { let file = files.next(); blobs.push(file.getBlob()); if (blobs.length >= 100) break; }
  if (blobs.length === 0) return ' (Tidak ada file bukti)';
  const zipBlob = Utilities.zip(blobs, 'Bukti_Transaksi_' + timeStr + '.zip'); backupFolder.createFile(zipBlob); return ' (+ ' + blobs.length + ' file bukti di-zip)';
}

function getAvailableBackups() {
  try {
    const folder = _getOrCreateBackupFolder_(); const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS); let list = [];
    while (files.hasNext()) {
      let file = files.next();
      if (file.getName().startsWith('DB_Reimbursement_')) {
        list.push({ id: file.getId(), name: file.getName(), date: Utilities.formatDate(file.getDateCreated(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm'), size: Math.round(file.getSize() / 1024) + ' KB', url: file.getUrl() });
      }
    }
    list.sort((a, b) => b.date.localeCompare(a.date)); return { ok: true, data: list };
  } catch (e) { return { ok: false, message: e.message }; }
}

function _writeBackupHistory_(h) { const sh = getSheetBackupHistory_(); if (!sh) return; sh.appendRow([h.ID, h.Tanggal, h.Jam, h.Nama_File, h.Ukuran, h.Status, h.Lokasi_Drive, h.Keterangan]); }

function getBackupHistory(limit) {
  try {
    const sh = getSheetBackupHistory_(); if (!sh) return { ok: false, message: 'Sheet Backup_History tidak ditemukan.' };
    const rows = sh.getDataRange().getValues().slice(1).filter(r => r[0]);
    const data = rows.map(r => {
      let ukuranVal = String(r[4] || '').trim();
      if (ukuranVal !== '' && ukuranVal !== '-' && !ukuranVal.toLowerCase().includes('kb') && !ukuranVal.toLowerCase().includes('mb')) ukuranVal = ukuranVal + ' KB';
      return { ID: String(r[0] || ''), Tanggal: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[1] || ''), Jam: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'HH:mm:ss') : String(r[2] || ''), Nama_File: String(r[3] || ''), Ukuran: ukuranVal, Status: String(r[5] || ''), Lokasi_Drive: String(r[6] || ''), Keterangan: String(r[7] || '') };
    }).reverse();
    const result = limit ? data.slice(0, limit) : data; return { ok: true, data: result, total: data.length };
  } catch (e) { return { ok: false, message: 'Error: ' + e.message }; }
}

function _cleanupOldBackups_() {
  try {
    const s = getBackupSettings(); if (!s.ok) return { deleted: 0 };
    const retentionDays = s.settings.Retention_Hari || 90; const cutoff = new Date(); cutoff.setDate(cutoff.getDate() - retentionDays);
    const folder = _getOrCreateBackupFolder_(); const files = folder.getFiles(); let deleted = 0;
    while (files.hasNext()) {
      const f = files.next(); if (!f.getName().startsWith('DB_Reimbursement_')) continue;
      if (f.getDateCreated() < cutoff) { try { f.setTrashed(true); deleted++; } catch (_) {} }
    }
    return { deleted: deleted };
  } catch (e) { return { deleted: 0 }; }
}

function _setupBackupTriggerInternal_(settings) {
  _removeBackupTriggerInternal_(); const freq = settings.Frekuensi; const jam = settings.Jam_Backup;
  if (freq === 'harian') ScriptApp.newTrigger(BACKUP_TRIGGER_FN).timeBased().everyDays(1).atHour(jam).inTimezone('Asia/Jakarta').create();
  else if (freq === 'mingguan') ScriptApp.newTrigger(BACKUP_TRIGGER_FN).timeBased().everyWeeks(1).onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(jam).inTimezone('Asia/Jakarta').create();
  else if (freq === 'bulanan') ScriptApp.newTrigger(BACKUP_TRIGGER_FN).timeBased().onMonthDay(1).atHour(jam).inTimezone('Asia/Jakarta').create();
}

function _removeBackupTriggerInternal_() { ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === BACKUP_TRIGGER_FN) ScriptApp.deleteTrigger(t); }); }
function performScheduledBackup() { const s = getBackupSettings(); if (!s.ok || !s.settings.Enabled) return; createBackupNow('Otomatis'); }

function restoreDatabaseFromBackup(backupFileId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(60000); const backupFile = DriveApp.getFileById(backupFileId); const backupSS = SpreadsheetApp.openById(backupFileId);
    const requiredSheets = ['Reimbursement', 'MasterKategori', 'RecycleBin']; const backupSheetNames = backupSS.getSheets().map(s => s.getName());
    for (let req of requiredSheets) if (!backupSheetNames.includes(req)) throw new Error('File backup tidak valid: Sheet ' + req + ' tidak ditemukan.');
    const preRestore = createBackupNow('Pre-Restore (Otomatis)'); if (!preRestore.ok) throw new Error('Gagal membuat backup pengaman. Restore dibatalkan.');
    const targetSS = getSS_(); let rowCount = 0;
    for (let sheetName of requiredSheets) {
      const targetSheet = targetSS.getSheetByName(sheetName); const sourceSheet = backupSS.getSheetByName(sheetName);
      const data = sourceSheet.getDataRange().getValues(); rowCount += data.length > 1 ? data.length - 1 : 0;
      if (targetSheet.getLastRow() > 1) targetSheet.getRange(2, 1, targetSheet.getLastRow() - 1, targetSheet.getLastColumn()).clearContent();
      if (data.length > 1) targetSheet.getRange(2, 1, data.length - 1, data[0].length).setValues(data.slice(1));
    }
    const rsSheet = getSheetRestoreHistory_(); if (rsSheet) rsSheet.appendRow(['RS-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHHmmss'), backupFileId, new Date(), 'Berhasil', rowCount, 'Di-restore dari file: ' + backupFile.getName()]);
    return { ok: true, message: `Restore berhasil! ${rowCount} baris data dipulihkan.` };
  } catch (e) {
    try { const rsSheet = getSheetRestoreHistory_(); if (rsSheet) rsSheet.appendRow(['RS-ERR-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHHmmss'), backupFileId || '-', new Date(), 'Gagal', 0, 'Error: ' + e.message]); } catch (_) {}
    return { ok: false, message: 'Error Restore: ' + e.message };
  } finally { try { lock.releaseLock(); } catch (_) {} }
}

function deleteBackupFile(driveUrl) {
  try {
    let fileId = ''; if (driveUrl.includes('/d/')) fileId = driveUrl.split('/d/')[1].split('/')[0]; else if (driveUrl.includes('id=')) fileId = driveUrl.split('id=')[1].split('&')[0];
    if (!fileId) return { ok: false, message: 'ID File tidak ditemukan di URL.' };
    try { const file = DriveApp.getFileById(fileId); file.setTrashed(true); } catch (e) {}
    const sh = getSheetBackupHistory_();
    if (sh) { const data = sh.getDataRange().getValues(); for (let i = data.length - 1; i >= 1; i--) if (String(data[i][6]).trim() === String(driveUrl).trim()) sh.deleteRow(i + 1); }
    return { ok: true, message: 'Riwayat dan file backup berhasil dihapus.' };
  } catch (e) { return { ok: false, message: 'Gagal menghapus: ' + e.message }; }
}

function getCalendarEvents() {
  try {
    const rows = getSheetReimb_().getDataRange().getValues().slice(1).filter(r => r[0]);
    const colors = { 'Belum Diinput': '#ef4444', 'Menunggu Dibayar': '#f59e0b', 'Sudah Cair': '#10b981', 'Ditolak': '#64748b' };
    const events = rows.map(r => {
      let tgl = r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || '');
      return { id: r[0], title: r[3] + ' (Rp ' + Number(r[8]).toLocaleString('id-ID') + ')', start: tgl, backgroundColor: colors[r[9]] || '#4f46e5', extendedProps: { status: r[9], kategori: r[3], sub: r[4], deskripsi: r[5] || '-', total: Number(r[8]) } };
    }).filter(e => e.start);
    return { ok: true, data: events };
  } catch (e) { return { ok: false, message: e.message }; }
}

function searchReimbursement(filters) {
  try {
    const rows = getSheetReimb_().getDataRange().getValues().slice(1).filter(r => r[0]);
    let data = rows.map(r => ({
      id: r[0], timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[1] || ''),
      tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
      kategori: r[3], sub: r[4], deskripsi: r[5], nilai: Number(r[6]) || 0, tarif: Number(r[7]) || 0, total: Number(r[8]) || 0, status: r[9]
    }));
    if (filters.keyword) {
      const kw = filters.keyword.toLowerCase();
      data = data.filter(r => String(r.id).toLowerCase().includes(kw) || String(r.deskripsi).toLowerCase().includes(kw) || String(r.kategori).toLowerCase().includes(kw) || String(r.sub).toLowerCase().includes(kw));
    }
    if (filters.status) data = data.filter(r => r.status === filters.status);
    if (filters.kategori) data = data.filter(r => r.kategori === filters.kategori);
    if (filters.startDate && filters.endDate) data = data.filter(r => r.tglReimb >= filters.startDate && r.tglReimb <= filters.endDate);
    if (filters.minNominal) data = data.filter(r => r.total >= Number(filters.minNominal));
    if (filters.maxNominal) data = data.filter(r => r.total <= Number(filters.maxNominal));
    let summary = { count: data.length, totalNominal: 0, pending: 0, cair: 0 };
    data.forEach(r => {
      summary.totalNominal += r.total;
      if (r.status === 'Menunggu Dibayar') summary.pending += r.total;
      if (r.status === 'Sudah Cair') summary.cair += r.total;
    });
    data.sort((a, b) => b.tglReimb > a.tglReimb ? 1 : -1);
    if (Object.values(filters).some(v => v)) {
      const shHistory = getSheetSearchHistory_();
      if (shHistory) shHistory.appendRow(['SRCH-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHHmmss'), filters.keyword || '-', JSON.stringify(filters), new Date(), data.length]);
    }
    return { ok: true, data: data, summary: summary };
  } catch (e) { return { ok: false, message: e.message }; }
}

function saveSearchQuery(name, filtersJson) {
  try {
    const sh = getSheetSavedSearch_(); if (!sh) return { ok: false, message: 'Sheet Saved_Search tidak ada.' };
    sh.appendRow(['SS-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHHmmss'), name, filtersJson, new Date()]);
    return { ok: true, message: 'Pencarian berhasil disimpan.' };
  } catch (e) { return { ok: false, message: e.message }; }
}

function getSavedSearches() {
  try {
    const sh = getSheetSavedSearch_(); if (!sh) return { ok: false, data: [] };
    const rows = sh.getDataRange().getValues().slice(1).filter(r => r[0]);
    return { ok: true, data: rows.map(r => ({ id: r[0], name: r[1], filter: r[2] })) };
  } catch (e) { return { ok: false, message: e.message }; }
}

function deleteSavedSearch(id) {
  try {
    const sh = getSheetSavedSearch_(); const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) { sh.deleteRow(i + 1); return { ok: true, message: 'Pencarian dihapus.' }; }
    }
    return { ok: false, message: 'Tidak ditemukan.' };
  } catch (e) { return { ok: false, message: e.message }; }
}

// ==========================================
// BILL CUSTOM POS — BACKEND
// ==========================================
const POS_SHEET_SETTINGS  = 'PosSettings';
const POS_SHEET_TRANSAKSI = 'PosTransactions';
const POS_SHEET_DETAIL    = 'PosDetail';
const POS_SHEET_MENU      = 'PosMenu';

function _posSheet_(name) { return getSS_().getSheetByName(name); }

function getPosBillSettings() {
  try {
    const sh = _posSheet_(POS_SHEET_SETTINGS);
    if (!sh || sh.getLastRow() < 2) return {};

    const data = sh.getDataRange().getValues();
    data.shift();

    const obj = {};
    data.forEach(row => {
      const key = String(row[0] || '').trim();
      if (!key) return;
      let v = row[1];
      if (typeof v === 'string') {
        v = v.trim();
        if ((v.startsWith('{') && v.endsWith('}')) || (v.startsWith('[') && v.endsWith(']'))) {
          try { v = JSON.parse(v); } catch (e) {}
        } else if (v === 'true' || v === 'TRUE') { v = true; }
        else if (v === 'false' || v === 'FALSE') { v = false; }
        else if (v !== '' && !isNaN(v)) { v = Number(v); }
      }
      obj[key] = v;
    });

    return obj;
  } catch (e) {
    console.error('[POS-BE] getPosBillSettings error:', e);
    return { __error: e.message };
  }
}

function savePosBillSettings(obj) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    let sh = _posSheet_(POS_SHEET_SETTINGS);
    if (!sh) {
      const ss = getSS_();
      sh = ss.insertSheet(POS_SHEET_SETTINGS);
    }

    const lastRow = sh.getLastRow();
    if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, 2).clearContent();

    if (sh.getLastRow() === 0 || sh.getRange(1, 1).getValue() === '') {
      sh.getRange(1, 1, 1, 2).setValues([['Key', 'Value']])
        .setBackground('#1a5276').setFontColor('#ffffff').setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    const rows = Object.keys(obj || {}).map(k => {
      let v = obj[k];
      if (v !== null && typeof v === 'object') v = JSON.stringify(v);
      return [k, v === undefined ? '' : v];
    });
    
    if (rows.length > 0) sh.getRange(2, 1, rows.length, 2).setValues(rows);

    return { ok: true, count: rows.length, store: obj.store || '' };
  } catch (e) {
    console.error('[POS-BE] savePosBillSettings error:', e);
    return { ok: false, message: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function savePosBillTransaction(p) {
  try {
    const shT = _posSheet_(POS_SHEET_TRANSAKSI);
    const shD = _posSheet_(POS_SHEET_DETAIL);
    if (!shT || !shD) return { ok: false, message: 'Sheet Pos transaksi tidak ada (PosTransactions / PosDetail).' };
    shT.appendRow([
      p.invoice, p.date, p.store, p.kasir, p.cust, p.meja, p.tipe,
      p.subtotal, p.disc, p.servicePct, p.serviceAmt, p.taxPct, p.taxAmt,
      p.roundingAmt, p.total, p.pay, p.change, p.method, p.template, p.width,
      JSON.stringify(p.items || []), new Date()
    ]);
    const detailRows = (p.items || []).map(it => [p.invoice, it.name, it.qty, it.price, it.qty * it.price]);
    if (detailRows.length) shD.getRange(shD.getLastRow() + 1, 1, detailRows.length, 5).setValues(detailRows);
    return { ok: true, invoice: p.invoice };
  } catch (e) { return { ok: false, message: e.message }; }
}

function getPosNextInvoice(format, dateStr) {
  try {
    const sh = _posSheet_(POS_SHEET_TRANSAKSI);
    const tz = 'Asia/Jakarta';
    let dateObj = new Date();
    if (dateStr) {
      const parts = dateStr.split(' ')[0].split('/');
      if (parts.length === 3) {
        dateObj = new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
      }
    }
    const ymd = Utilities.formatDate(dateObj, tz, 'yyyyMMdd');
    const ym = Utilities.formatDate(dateObj, tz, 'yyyyMM');
    const yymmdd = Utilities.formatDate(dateObj, tz, 'yyMMdd');

    let prefix = ''; let pad = 3;
    switch (format || 'INV-YYYYMMDD-NNN') {
      case 'INV-YYYYMMDD-NNN': prefix = 'INV-' + ymd + '-'; pad = 3; break;
      case 'INV-YYYYMM-NNN':   prefix = 'INV-' + ym + '-'; pad = 3; break;
      case 'INV-YYMMDD-NNN':   prefix = 'INV-' + yymmdd + '-'; pad = 3; break;
      case 'INV-NNNN':         prefix = 'INV-'; pad = 4; break;
      case 'YYYYMMDD-NNN':     prefix = ymd + '-'; pad = 3; break;
      case 'TRX-YYYYMMDD-NNN': prefix = 'TRX-' + ymd + '-'; pad = 3; break;
      case 'INV/YYYYMMDD/NNN': prefix = 'INV/' + ymd + '/'; pad = 3; break;
      case 'ORD-YYYYMMDD-NNN': prefix = 'ORD-' + ymd + '-'; pad = 3; break;
      case 'INV.YYYYMMDD.NNN': prefix = 'INV.' + ymd + '.'; pad = 3; break;
      default:                 prefix = 'INV-' + ymd + '-'; pad = 3; break;
    }

    if (!sh || sh.getLastRow() < 2) return prefix + String(1).padStart(pad, '0');

    const data = sh.getDataRange().getValues();
    let max = 0;
    for (let i = 1; i < data.length; i++) {
      const inv = String(data[i][0] || '');
      if (inv.indexOf(prefix) === 0) {
        const tail = inv.substring(prefix.length);
        const n = parseInt(tail, 10);
        if (!isNaN(n) && n > max) max = n;
      }
    }
    return prefix + String(max + 1).padStart(pad, '0');
  } catch (e) {
    const ymd = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
    return 'INV-' + ymd + '-001';
  }
}

function getPosMenuList() {
  try {
    const sh = _posSheet_(POS_SHEET_MENU);
    if (!sh || sh.getLastRow() < 2) return [];
    const data = sh.getDataRange().getValues(); data.shift();
    return data.filter(r => r[0] !== '' && r[0] !== null).map(r => ({ id: r[0], nama: r[1], harga: Number(r[2]) || 0, kategori: r[3] || '', deskripsi: r[4] || '' }));
  } catch (e) { return []; }
}

function savePosMenuItem(obj) {
  try {
    const sh = _posSheet_(POS_SHEET_MENU);
    if (!sh) return { ok: false, message: 'Sheet PosMenu tidak ada.' };
    const lastRow = sh.getLastRow();
    let newId = 1;
    if (lastRow > 1) {
      const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(v => Number(v)).filter(n => !isNaN(n));
      newId = (ids.length ? Math.max.apply(null, ids) : 0) + 1;
    }
    sh.appendRow([newId, obj.nama, Number(obj.harga) || 0, obj.kategori || '', obj.deskripsi || '', new Date()]);
    return { ok: true, id: newId };
  } catch (e) { return { ok: false, message: e.message }; }
}

function deletePosMenuItem(id) {
  try {
    const sh = _posSheet_(POS_SHEET_MENU);
    if (!sh) return { ok: false, message: 'Sheet PosMenu tidak ada.' };
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) if (Number(data[i][0]) === Number(id)) { sh.deleteRow(i + 1); return { ok: true }; }
    return { ok: false, message: 'Menu tidak ditemukan' };
  } catch (e) { return { ok: false, message: e.message }; }
}

// ==========================================
// 🚀 FITUR V4: AUTO RECON & MANUAL RECON
// ==========================================

function parsePermataEmail(body) {
  const cleanBody = body.replace(/\s+/g, ' ');
  const nominalMatch = cleanBody.match(/Nominal\s*:\s*IDR\s*([\d,.]+)/i);
  const refMatch = cleanBody.match(/Nomor\s*Referensi\s*Transaksi\s*:\s*(\d+)/i);
  const tglMatch = cleanBody.match(/Tanggal\s*:\s*(\d{1,2}\s*\w+\s*\d{4})/i);
  const jamMatch = cleanBody.match(/Jam\s*:\s*(\d{2}:\d{2}:\d{2})/i);

  if (!nominalMatch || !refMatch) return null;

  let rawNominal = nominalMatch[1];
  if (rawNominal.includes('.')) rawNominal = rawNominal.split('.')[0]; 
  let nominal = parseInt(rawNominal.replace(/,/g, ''), 10); 

  return {
    nominal: nominal,
    noRef: refMatch[1].trim(),
    tanggal: tglMatch ? tglMatch[1].trim() : '',
    jam: jamMatch ? jamMatch[1].trim() : ''
  };
}

function fetchBankEmails() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);

    const shMut = getSheetBankMutations_();
    if (!shMut) return { ok: false, message: 'Sheet BankMutations tidak ditemukan.' };

    const dataMut = shMut.getDataRange().getValues();

    const query = 'from:"contact.center@permatabank.co.id" subject:"Permata Bank: Incoming Transfer" newer_than:30d';
    const threads = GmailApp.search(query);
    let newMutations = 0;

    threads.forEach((thread) => {
      const messages = thread.getMessages();
      messages.forEach(msg => {
        const body = msg.getPlainBody(); 
        
        const isKreditur = body.includes('KREDITUR PAYROLL NEW PEB');
        const isRekening = body.includes('1240XXXX83'); //rekening di gmail
        const isRicky    = body.includes('RICKY MA'); // nama ubah ke nama mu

        if (!isKreditur || !isRekening || !isRicky) return;

        const parsed = parsePermataEmail(body);
        if (!parsed || parsed.nominal <= 0 || !parsed.noRef) return;
        
        let isDuplicate = false;
        for (let i = 1; i < dataMut.length; i++) {
           if (String(dataMut[i][4]).trim() === parsed.noRef) {
              isDuplicate = true;
              break;
           }
        }

        if (!isDuplicate) {
           // V4: 9 Kolom (Append empty string for ID Recon)
           shMut.appendRow([msg.getId(), parsed.tanggal, parsed.jam, parsed.nominal, parsed.noRef, 'Pending', '', 'Menunggu pencocokan otomatis', '']);
           newMutations++;
           console.log(`💾 BERHASIL DISIMPAN: Rp ${parsed.nominal} - Ref: ${parsed.noRef}`);
        }
      });
    });

    if (newMutations === 0) {
      return { ok: true, message: 'Tidak ada email mutasi baru yang perlu disimpan.' };
    }

    const reconResult = autoReconcileAll();
    return { ok: true, message: `Berhasil input ${newMutations} mutasi baru. ${reconResult.message}` };

  } catch (e) {
    return { ok: false, message: 'Error: ' + e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function autoReconcileAll() {
  try {
    const shReimb = getSheetReimb_();
    const shMut = getSheetBankMutations_();
    const now = new Date();
    const reconId = generateReconID(); 

    const dataMut = shMut.getDataRange().getValues();
    const pendingMutations = [];
    for (let i = 1; i < dataMut.length; i++) {
      if (dataMut[i][5] === 'Pending') {
        pendingMutations.push({
          rowIndex: i + 1, nominal: Number(dataMut[i][3]), noRef: String(dataMut[i][4])
        });
      }
    }

    if (pendingMutations.length === 0) return { ok: true, message: 'Tidak ada mutasi pending.' };

    const dataReimb = shReimb.getDataRange().getValues();
    const pendingReimb = [];
    let totalPendingReimb = 0;

    for (let i = 1; i < dataReimb.length; i++) {
      if (dataReimb[i][9] === STATUS_PENDING) {
        pendingReimb.push({
          rowIndex: i + 1, id: dataReimb[i][0], total: Number(dataReimb[i][8])
        });
        totalPendingReimb += Number(dataReimb[i][8]);
      }
    }

    if (pendingReimb.length === 0) return { ok: true, message: 'Tidak ada Reimbursement yang menunggu bayar.' };

    let autoReconCount = 0;
    let exceptionCount = 0;

    pendingMutations.forEach(mut => {
      if (mut.nominal === totalPendingReimb) {
        
        let processedIds = []; // ✅ TAMBAHAN: Array untuk menampung ID Reimb

        pendingReimb.forEach(r => {
          shReimb.getRange(r.rowIndex, 10).setValue(STATUS_CAIR); 
          shReimb.getRange(r.rowIndex, 11).setValue(now);         
          shReimb.getRange(r.rowIndex, 14).setValue(now);         
          shReimb.getRange(r.rowIndex, 15).setValue(mut.noRef);   
          shReimb.getRange(r.rowIndex, 16).setValue(reconId);     
          _logStatusChange_(r.id, STATUS_PENDING, STATUS_CAIR);
          
          processedIds.push(r.id); // ✅ TAMBAHAN: Simpan ID yang dicairkan
        });

        shMut.getRange(mut.rowIndex, 6).setValue('Auto Reconciled');
        // ✅ PERBAIKAN: Tulis ID Reimbursement aslinya, bukan teks "SEMUA DATA PENDING"
        shMut.getRange(mut.rowIndex, 7).setValue(processedIds.join(', ')); 
        shMut.getRange(mut.rowIndex, 8).setValue('Cocok 100% dengan total keseluruhan.');
        shMut.getRange(mut.rowIndex, 9).setValue(reconId);        
        
        autoReconCount++;
        totalPendingReimb = 0; 
        pendingReimb.length = 0;

      } else {
        shMut.getRange(mut.rowIndex, 6).setValue('Exception');
        shMut.getRange(mut.rowIndex, 8).setValue('Nominal tidak cocok dengan Total Menunggu Bayar (Rp ' + totalPendingReimb + ')');
        exceptionCount++;
      }
    });

    let msg = '';
    if (autoReconCount > 0) msg += `${autoReconCount} mutasi berhasil di-recon otomatis. `;
    if (exceptionCount > 0) msg += `${exceptionCount} mutasi masuk daftar Exception.`;
    
    return { ok: true, message: msg || 'Selesai memproses mutasi.' };

  } catch (e) {
    return { ok: false, message: 'Error Auto Recon: ' + e.message };
  }
}

function forceCheckEmail() {
  return fetchBankEmails();
}

function getAutoReconData() {
  try {
    const shMut = getSheetBankMutations_();
    const shReimb = getSheetReimb_();
    
    if (!shMut) throw new Error('Sheet "BankMutations" tidak ditemukan.');
    if (!shReimb) throw new Error('Sheet "Reimbursement" tidak ditemukan.');

    let mutData = [];
    if (shMut.getLastRow() > 1) {
      const rows = shMut.getDataRange().getValues().slice(1);
      mutData = rows.filter(r => r[0] && (r[5] === 'Exception' || r[5] === 'Pending')).map(r => {
        // ✅ PERBAIKAN FORMAT TANGGAL & JAM
        let tglStr = '';
        if (r[1] instanceof Date) {
           tglStr = Utilities.formatDate(r[1], 'Asia/Jakarta', 'dd MMM yyyy');
        } else {
           // Jika string, biarkan utuh (jangan dipotong)
           tglStr = String(r[1] || '').trim(); 
        }

        let jamStr = '';
        if (r[2] instanceof Date) {
           jamStr = Utilities.formatDate(r[2], 'Asia/Jakarta', 'HH:mm');
        } else {
           jamStr = String(r[2] || '').trim();
        }

        return {
          emailId: String(r[0]), 
          tgl: tglStr, 
          jam: jamStr, 
          nominal: Number(r[3]) || 0, 
          noRef: String(r[4] || ''), 
          status: String(r[5] || ''), 
          catatan: String(r[7] || '')
        };
      });
    }

    let reimbData = [];
    if (shReimb.getLastRow() > 1) {
      const rows = shReimb.getDataRange().getValues().slice(1);
      reimbData = rows.filter(r => r[0] && r[9] === STATUS_PENDING).map(r => ({
        id: String(r[0]), 
        tglReimb: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[2] || ''),
        kategori: String(r[3] || ''), 
        sub: String(r[4] || ''), 
        deskripsi: String(r[5] || ''), 
        total: Number(r[8]) || 0
      }));
    }

    return { ok: true, mutations: mutData, reimbursements: reimbData };
  } catch (e) {
    return { ok: false, message: e.message };
  }
}

function ignoreBankMutation(emailId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const shMut = getSheetBankMutations_();
    const dataMut = shMut.getDataRange().getValues();
    
    for (let i = 1; i < dataMut.length; i++) {
      if (String(dataMut[i][0]) === String(emailId)) {
        shMut.getRange(i + 1, 6).setValue('Ignored');
        shMut.getRange(i + 1, 8).setValue('Diabaikan manual oleh user');
        return { ok: true, message: 'Mutasi berhasil diabaikan.' };
      }
    }
    return { ok: false, message: 'Mutasi tidak ditemukan.' };
  } catch (e) {
    return { ok: false, message: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function submitManualRecon(emailId, noRef, reimbIds) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const shReimb = getSheetReimb_();
    const shMut = getSheetBankMutations_();
    const now = new Date();
    const reconId = generateReconID(); // V4: Generate Batch ID
    let updatedCount = 0;

    const dataReimb = shReimb.getDataRange().getValues();
    for (let i = 1; i < dataReimb.length; i++) {
      if (reimbIds.includes(String(dataReimb[i][0]))) {
        shReimb.getRange(i + 1, 10).setValue(STATUS_CAIR);
        shReimb.getRange(i + 1, 11).setValue(now);
        shReimb.getRange(i + 1, 14).setValue(now);
        shReimb.getRange(i + 1, 15).setValue(noRef);
        shReimb.getRange(i + 1, 16).setValue(reconId); // V4: Set ID Recon
        _logStatusChange_(dataReimb[i][0], STATUS_PENDING, STATUS_CAIR);
        updatedCount++;
      }
    }

    const dataMut = shMut.getDataRange().getValues();
    for (let i = 1; i < dataMut.length; i++) {
      if (String(dataMut[i][0]) === String(emailId)) {
        shMut.getRange(i + 1, 6).setValue('Manual Reconciled');
        shMut.getRange(i + 1, 7).setValue(reimbIds.join(', '));
        shMut.getRange(i + 1, 8).setValue('Disambungkan manual oleh user');
        shMut.getRange(i + 1, 9).setValue(reconId);      // V4: Set ID Recon
        break;
      }
    }

    SpreadsheetApp.flush();
    return { ok: true, message: `Berhasil menyambungkan ${updatedCount} data Reimbursement.` };
  } catch (e) {
    return { ok: false, message: e.message };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function getBankMutationHistory() {
  try {
    const sh = getSheetBankMutations_();
    if (!sh || sh.getLastRow() <= 1) return { ok: true, data: [] };

    const rows = sh.getDataRange().getValues().slice(1);
    const history = rows.filter(r => r[5] === 'Auto Reconciled' || r[5] === 'Manual Reconciled' || r[5] === 'Ignored').map(r => {
      // ✅ PERBAIKAN FORMAT TANGGAL & JAM
      let tglStr = r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Jakarta', 'dd MMM yyyy') : String(r[1] || '').trim();
      let jamStr = r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Jakarta', 'HH:mm') : String(r[2] || '').trim();

      return {
        emailId: String(r[0] || ''),
        tgl: tglStr,
        jam: jamStr,
        nominal: Number(r[3]) || 0,
        noRef: String(r[4] || ''),
        status: String(r[5] || ''),
        reimbIds: String(r[6] || '-'),
        idRecon: String(r[8] || '-')
      };
    });

    history.reverse();
    return { ok: true, data: history };
  } catch (e) {
    return { ok: false, message: e.message };
  }
}
// ==========================================
// FITUR ROLLBACK / UNDO RECON
// ==========================================
function rollbackRecon(emailId, originalStatus) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const shMut = getSheetBankMutations_();
    const shReimb = getSheetReimb_();
    const dataMut = shMut.getDataRange().getValues();
    
    let targetRow = -1;
    let idRecon = '';
    let reimbIdsStr = '';

    // 1. Cari baris Mutasi
    for (let i = 1; i < dataMut.length; i++) {
      if (String(dataMut[i][0]) === String(emailId)) {
        targetRow = i + 1;
        idRecon = String(dataMut[i][8] || ''); 
        reimbIdsStr = String(dataMut[i][6] || ''); 
        break;
      }
    }

    if (targetRow === -1) return { ok: false, message: 'Mutasi tidak ditemukan.' };

    // 2. Jika statusnya Reconciled, kembalikan data Reimbursement-nya
    if (originalStatus === 'Auto Reconciled' || originalStatus === 'Manual Reconciled') {
      const dataReimb = shReimb.getDataRange().getValues();
      for (let i = 1; i < dataReimb.length; i++) {
        let isMatched = false;
        // Cocokkan berdasarkan ID Recon atau ID Reimb
        if (idRecon && idRecon !== '-' && String(dataReimb[i][15]) === idRecon) {
            isMatched = true;
        } else if (reimbIdsStr && reimbIdsStr !== '-' && reimbIdsStr.includes(String(dataReimb[i][0]))) {
            isMatched = true;
        }

        if (isMatched) {
          shReimb.getRange(i + 1, 10).setValue(STATUS_PENDING); // Kembali ke Menunggu Dibayar
          shReimb.getRange(i + 1, 11).setValue(''); // Hapus Tgl Cair
          shReimb.getRange(i + 1, 15).setValue(''); // Hapus No Ref Bank
          shReimb.getRange(i + 1, 16).setValue(''); // Hapus ID Recon
          _logStatusChange_(dataReimb[i][0], STATUS_CAIR, STATUS_PENDING);
        }
      }
    }

    // 3. Kembalikan status Mutasi menjadi Exception
    shMut.getRange(targetRow, 6).setValue('Exception');
    shMut.getRange(targetRow, 7).setValue('');
    shMut.getRange(targetRow, 9).setValue('');
    shMut.getRange(targetRow, 8).setValue('Dibatalkan / Rollback oleh user');

    SpreadsheetApp.flush();
    return { ok: true, message: 'Berhasil dibatalkan. Data kembali ke daftar Exception.' };
  } catch(e) {
    return { ok: false, message: e.message };
  } finally {
    try { lock.releaseLock(); } catch(_) {}
  }
}

function setEmailTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'fetchBankEmails') ScriptApp.deleteTrigger(t);
  });

  const createTrigger = (day, hour) => {
    ScriptApp.newTrigger('fetchBankEmails')
      .timeBased()
      .onWeekDay(day)
      .atHour(hour)
      .inTimezone('Asia/Jakarta')
      .create();
  };

  createTrigger(ScriptApp.WeekDay.WEDNESDAY, 23);
  createTrigger(ScriptApp.WeekDay.THURSDAY, 2);
  createTrigger(ScriptApp.WeekDay.THURSDAY, 9);
  createTrigger(ScriptApp.WeekDay.THURSDAY, 12);

  console.log('✅ Trigger Auto Recon berhasil dipasang.');
  try { SpreadsheetApp.getUi().alert('✅ Jadwal Auto-Cek Email berhasil dipasang:\n- Rabu 23:00\n- Kamis 02:00, 09:00, 12:00'); } catch(e) {}
}