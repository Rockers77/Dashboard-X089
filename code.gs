/**
 * ============================================================================
 * ADVANCED BUSINESS INTELLIGENCE DASHBOARD — BACKEND (Code.gs)
 * Store: iBox Lippo Plaza Kendari (X089)
 * ============================================================================
 */

const CONFIG = {
  SPREADSHEET_ID: '1tKXrP6IFMA7Xt5odAh1GQrdH3eScPz4nGydkC4cbVuQ',
  DRIVE_FOLDER_NAME: 'Dashboard',
  PHOTO_SUBFOLDER_NAME: 'Staff Photos',
  SHEETS: {
    SALES: 'Data Mentahan Sales',
    PAYMENT: 'Data Payment',
    STAFF: 'Staff',
    TARGET: 'Monthly Target',
    TARGET_HISTORY: 'Target History',
    STOCK: 'Stock',
    SETTINGS: 'Settings',
    IMPORT_HISTORY: 'Import History'
  },
  DEFAULT_STORE_NAME: 'IBOX LIPPO PLAZA KENDARI',
  MAX_UPLOAD_IMAGE_BYTES: 3 * 1024 * 1024 // 3 MB
};

/**
 * Entry point Web App
 */
function doGet(e) {
  ensureSupportingSheets_();
  const template = HtmlService.createTemplateFromFile('Index');
  return template
    .evaluate()
    .setTitle('iBox BI Dashboard — Performance & Analytics')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Helper untuk modular HTML include
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Mendapatkan instance Spreadsheet secara aman
 */
function getSpreadsheet_() {
  try {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  } catch (err) {
    throw new Error('Spreadsheet tidak ditemukan atau akses ditolak (ID: ' + CONFIG.SPREADSHEET_ID + '). ' + err.message);
  }
}

/**
 * Mengambil atau membuat folder Google Drive "Dashboard" dan subfolder "Staff Photos"
 */
function getOrCreateDriveFolder_(parentFolder, name) {
  const iter = parentFolder ? parentFolder.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (iter.hasNext()) {
    return iter.next();
  }
  return parentFolder ? parentFolder.createFolder(name) : DriveApp.createFolder(name);
}

/**
 * Inisialisasi manual atau otomatis untuk sheet pendukung
 */
function setupDatabase() {
  ensureSupportingSheets_();
  return { success: true, message: 'Database & sheet pendukung berhasil diverifikasi.' };
}

function ensureSupportingSheets_() {
  const ss = getSpreadsheet_();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  // 1. Staff
  let staffSheet = ss.getSheetByName(CONFIG.SHEETS.STAFF);
  if (!staffSheet) {
    staffSheet = ss.insertSheet(CONFIG.SHEETS.STAFF);
    const headers = ['Staff ID', 'NIK', 'Nama', 'Posisi', 'Status', 'Target Bobot (%)', 'Target Nominal', 'Photo URL', 'Email', 'Updated At'];
    const seedStaff = [
      ['STF-001', '8202617044', 'Ayu Andira', 'ERO', 'Aktif', 22, 2404376765, '', '', nowStr],
      ['STF-002', '8202601069', 'Muh Adel Yaumil Awal', 'ERO', 'Aktif', 21, 2295086912, '', '', nowStr],
      ['STF-003', '8202608274', 'Romin', 'ERO', 'Aktif', 21, 2295086912, '', '', nowStr],
      ['STF-004', '8202610119', 'Widyasari Solihin Putri', 'ERO', 'Aktif', 20, 2185797059, '', '', nowStr],
      ['STF-005', '8202617387', "Fidyah Ananda Al'Asror", 'ERO', 'Aktif', 16, 1748637647, '', '', nowStr]
    ];
    staffSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    staffSheet.getRange(2, 1, seedStaff.length, headers.length).setValues(seedStaff);
  }

  // 2. Monthly Target
  let targetSheet = ss.getSheetByName(CONFIG.SHEETS.TARGET);
  if (!targetSheet) {
    targetSheet = ss.insertSheet(CONFIG.SHEETS.TARGET);
    const headers = ['Target ID', 'Periode', 'Store Target', 'Operational Days', 'Holidays', 'Notes', 'Updated By', 'Updated At'];
    const seedTarget = [
      ['TGT-2026-12', '2026-12', 10928985295, 31, 0, 'Target awal Desember 2026 (Master Excel)', 'System', nowStr]
    ];
    targetSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    targetSheet.getRange(2, 1, seedTarget.length, headers.length).setValues(seedTarget);
  }

  // 3. Target History
  if (!ss.getSheetByName(CONFIG.SHEETS.TARGET_HISTORY)) {
    const s = ss.insertSheet(CONFIG.SHEETS.TARGET_HISTORY);
    s.getRange(1, 1, 1, 8).setValues([['History ID', 'Periode', 'Old Target', 'New Target', 'Operational Days', 'Changed By', 'Changed At', 'Reason']]).setFontWeight('bold');
  }

  // 4. Stock (kosong sesuai prinsip no-dummy)
  if (!ss.getSheetByName(CONFIG.SHEETS.STOCK)) {
    const s = ss.insertSheet(CONFIG.SHEETS.STOCK);
    s.getRange(1, 1, 1, 7).setValues([['SKU', 'Product Name', 'Category', 'Current Stock', 'Minimum Stock', 'Target DOS', 'Last Updated']]).setFontWeight('bold');
  }

  // 5. Settings
  let settingsSheet = ss.getSheetByName(CONFIG.SHEETS.SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(CONFIG.SHEETS.SETTINGS);
    const headers = ['Key', 'Value', 'Description', 'Updated At'];
    const seedSettings = [
      ['default_metric', 'gross', 'Metrik utama default (gross / srp)', nowStr],
      ['estimation_mode', 'calendar', 'Mode estimasi (calendar / operational / elapsed)', nowStr],
      ['auto_refresh_sec', '0', 'Interval auto-refresh dalam detik (0 = nonaktif)', nowStr],
      ['store_name', CONFIG.DEFAULT_STORE_NAME, 'Nama toko aktif', nowStr]
    ];
    settingsSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    settingsSheet.getRange(2, 1, seedSettings.length, headers.length).setValues(seedSettings);
  }

  // 6. Import History
  if (!ss.getSheetByName(CONFIG.SHEETS.IMPORT_HISTORY)) {
    const s = ss.insertSheet(CONFIG.SHEETS.IMPORT_HISTORY);
    s.getRange(1, 1, 1, 9).setValues([['Import ID', 'Target Sheet', 'File Name', 'Mode', 'Total Rows', 'Inserted Rows', 'Skipped Duplicates', 'Imported By', 'Imported At']]).setFontWeight('bold');
  }
}

/**
 * ============================================================================
 * PARSERS & HELPERS
 * ============================================================================
 */

function buildHeaderMap_(headerRow) {
  const map = {};
  for (let i = 0; i < headerRow.length; i++) {
    const key = String(headerRow[i] || '').trim().toLowerCase();
    if (key && map[key] === undefined) {
      map[key] = i;
    }
  }
  return map;
}

function getCol_(row, map, aliases, fallback) {
  for (let i = 0; i < aliases.length; i++) {
    const idx = map[aliases[i].toLowerCase()];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return fallback !== undefined ? fallback : '';
}

function parseIdNumber_(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return isFinite(val) ? val : 0;
  let s = String(val).trim();
  if (!s || s === '-' || /^#+$/.test(s)) return 0;

  // Format notasi ilmiah Indonesia: "-3,50E+07"
  if (/^-?\d+(,\d+)?[eE][+-]?\d+$/.test(s)) {
    const n = Number(s.replace(',', '.'));
    return isFinite(n) ? n : 0;
  }
  // Format ribuan bertitik Indonesia: "27.476.577" atau "-499.000"
  if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) {
    const n = Number(s.replace(/\./g, ''));
    return isFinite(n) ? n : 0;
  }
  // Format umum: bersihkan simbol mata uang/spasi
  s = s.replace(/[^\d.,-]/g, '');
  if (s.indexOf(',') !== -1 && s.indexOf('.') !== -1) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (s.indexOf(',') !== -1) {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  return isFinite(n) ? n : 0;
}

function parseDateIso_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);

  // Format DD/MM/YY atau DD/MM/YYYY
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const dd = m[1].padStart(2, '0');
    const mm = m[2].padStart(2, '0');
    let yyyy = m[3];
    if (yyyy.length === 2) yyyy = '20' + yyyy;
    return yyyy + '-' + mm + '-' + dd;
  }
  return '';
}

function normalizeEroName_(rawEro) {
  const s = String(rawEro || '').trim();
  if (!s) return 'Non-ERO';
  return s.replace(/^\d+\s*-\s*/, '').trim();
}

function getCurrentUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || 'Administrator';
  } catch (e) {
    return 'Administrator';
  }
}

/**
 * ============================================================================
 * MAIN DATA LOADER (BATCH READ)
 * ============================================================================
 */

function getDashboardPayload() {
  ensureSupportingSheets_();
  const ss = getSpreadsheet_();
  const tz = Session.getScriptTimeZone();
  const syncTime = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  // 1. Baca Sales
  const salesSheet = ss.getSheetByName(CONFIG.SHEETS.SALES);
  if (!salesSheet) throw new Error('Sheet "' + CONFIG.SHEETS.SALES + '" tidak ditemukan.');
  const salesRaw = salesSheet.getDataRange().getValues();
  const salesList = [];
  if (salesRaw.length > 1) {
    const hMap = buildHeaderMap_(salesRaw[0]);
    for (let r = 1; r < salesRaw.length; r++) {
      const row = salesRaw[r];
      const pos = String(getCol_(row, hMap, ['POS'])).trim();
      const dateIso = parseDateIso_(getCol_(row, hMap, ['Order Date']));
      if (!pos && !dateIso) continue;
      salesList.push({
        pos: pos,
        date: dateIso,
        nik: String(getCol_(row, hMap, ['NIK'])).trim(),
        ero: normalizeEroName_(getCol_(row, hMap, ['ERO'])),
        customer: String(getCol_(row, hMap, ['Customer Name'])).trim(),
        material: String(getCol_(row, hMap, ['Material'])).trim(),
        article: String(getCol_(row, hMap, ['Article Desc', 'Type 2'])).trim(),
        brand: String(getCol_(row, hMap, ['Brand'])).trim(),
        itemGroup: String(getCol_(row, hMap, ['Item Group'])).trim() || 'Lainnya',
        itemGroup2: String(getCol_(row, hMap, ['Item Group 2'])).trim() || 'Lainnya',
        catApple: String(getCol_(row, hMap, ['Cat Apple'])).trim() || 'Non-Apple',
        qty: parseIdNumber_(getCol_(row, hMap, ['Quantity'])),
        price: parseIdNumber_(getCol_(row, hMap, ['Price'])),
        discount: parseIdNumber_(getCol_(row, hMap, ['Discount'])),
        srp: parseIdNumber_(getCol_(row, hMap, ['SRP'])),
        gross: parseIdNumber_(getCol_(row, hMap, ['Gross'])),
        week: parseIdNumber_(getCol_(row, hMap, ['Week'])),
        month: parseIdNumber_(getCol_(row, hMap, ['Month'])),
        year: parseIdNumber_(getCol_(row, hMap, ['Year']))
      });
    }
  }

  // 2. Baca Payment
  const paySheet = ss.getSheetByName(CONFIG.SHEETS.PAYMENT);
  if (!paySheet) throw new Error('Sheet "' + CONFIG.SHEETS.PAYMENT + '" tidak ditemukan.');
  const payRaw = paySheet.getDataRange().getValues();
  const paymentList = [];
  if (payRaw.length > 1) {
    const hMap = buildHeaderMap_(payRaw[0]);
    for (let r = 1; r < payRaw.length; r++) {
      const row = payRaw[r];
      const pos = String(getCol_(row, hMap, ['POS Number / Order Number', 'POS'])).trim();
      const dateIso = parseDateIso_(getCol_(row, hMap, ['Transaction Date']));
      if (!pos && !dateIso) continue;
      paymentList.push({
        pos: pos,
        date: dateIso,
        payment: String(getCol_(row, hMap, ['PAYMENT'])).trim() || 'LAINNYA',
        type2: String(getCol_(row, hMap, ['TYPE 2'])).trim() || '-',
        bank: String(getCol_(row, hMap, ['Bank Name'])).trim(),
        issuer: String(getCol_(row, hMap, ['Main Issuer Desc.'])).trim(),
        amount: parseIdNumber_(getCol_(row, hMap, ['Amount main Issuer'])),
        cashback: parseIdNumber_(getCol_(row, hMap, ['Cashback amount'])),
        customer: String(getCol_(row, hMap, ['Customer Name'])).trim(),
        approval: String(getCol_(row, hMap, ['Approval Code'])).trim(),
        week: parseIdNumber_(getCol_(row, hMap, ['WEEK'])),
        month: parseIdNumber_(getCol_(row, hMap, ['MONTH'])),
        year: parseIdNumber_(getCol_(row, hMap, ['YEAR']))
      });
    }
  }

  // 3. Baca Staff
  const staffList = readTableAsObjects_(ss.getSheetByName(CONFIG.SHEETS.STAFF)).map(s => ({
    id: String(s['Staff ID'] || ''),
    nik: String(s['NIK'] || ''),
    nama: String(s['Nama'] || ''),
    posisi: String(s['Posisi'] || 'ERO'),
    status: String(s['Status'] || 'Aktif'),
    weight: parseIdNumber_(s['Target Bobot (%)']),
    target: parseIdNumber_(s['Target Nominal']),
    photoUrl: String(s['Photo URL'] || ''),
    email: String(s['Email'] || ''),
    updatedAt: String(s['Updated At'] || '')
  }));

  // 4. Baca Monthly Target
  const targetList = readTableAsObjects_(ss.getSheetByName(CONFIG.SHEETS.TARGET)).map(t => ({
    id: String(t['Target ID'] || ''),
    periode: String(t['Periode'] || ''),
    storeTarget: parseIdNumber_(t['Store Target']),
    operationalDays: parseIdNumber_(t['Operational Days']) || 30,
    holidays: parseIdNumber_(t['Holidays']),
    notes: String(t['Notes'] || ''),
    updatedBy: String(t['Updated By'] || ''),
    updatedAt: String(t['Updated At'] || '')
  }));

  // 5. Baca Target History
  const targetHistory = readTableAsObjects_(ss.getSheetByName(CONFIG.SHEETS.TARGET_HISTORY)).map(h => ({
    id: String(h['History ID'] || ''),
    periode: String(h['Periode'] || ''),
    oldTarget: parseIdNumber_(h['Old Target']),
    newTarget: parseIdNumber_(h['New Target']),
    operationalDays: parseIdNumber_(h['Operational Days']),
    changedBy: String(h['Changed By'] || ''),
    changedAt: String(h['Changed At'] || ''),
    reason: String(h['Reason'] || '')
  })).reverse();

  // 6. Baca Stock
  const stockList = readTableAsObjects_(ss.getSheetByName(CONFIG.SHEETS.STOCK)).map(st => ({
    sku: String(st['SKU'] || ''),
    productName: String(st['Product Name'] || ''),
    category: String(st['Category'] || ''),
    currentStock: parseIdNumber_(st['Current Stock']),
    minStock: parseIdNumber_(st['Minimum Stock']),
    targetDos: parseIdNumber_(st['Target DOS']) || 21,
    lastUpdated: String(st['Last Updated'] || '')
  }));

  // 7. Baca Settings
  const settingsObj = {};
  readTableAsObjects_(ss.getSheetByName(CONFIG.SHEETS.SETTINGS)).forEach(row => {
    if (row['Key']) settingsObj[String(row['Key'])] = String(row['Value'] || '');
  });

  // 8. Baca Import History
  const importHistory = readTableAsObjects_(ss.getSheetByName(CONFIG.SHEETS.IMPORT_HISTORY)).map(im => ({
    id: String(im['Import ID'] || ''),
    targetSheet: String(im['Target Sheet'] || ''),
    fileName: String(im['File Name'] || ''),
    mode: String(im['Mode'] || ''),
    totalRows: parseIdNumber_(im['Total Rows']),
    insertedRows: parseIdNumber_(im['Inserted Rows']),
    skippedDuplicates: parseIdNumber_(im['Skipped Duplicates']),
    importedBy: String(im['Imported By'] || ''),
    importedAt: String(im['Imported At'] || '')
  })).reverse().slice(0, 50);

  return {
    success: true,
    lastSync: syncTime,
    userEmail: getCurrentUserEmail_(),
    sales: salesList,
    payments: paymentList,
    staff: staffList,
    targets: targetList,
    targetHistory: targetHistory,
    stock: stockList,
    settings: settingsObj,
    importHistory: importHistory
  };
}

function readTableAsObjects_(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h || '').trim());
  const out = [];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    if (row.every(c => c === '' || c === null || c === undefined)) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      if (headers[c]) obj[headers[c]] = row[c];
    }
    out.push(obj);
  }
  return out;
}

/**
 * ============================================================================
 * MUTATION ENDPOINTS (WITH SERVER-SIDE VALIDATION)
 * ============================================================================
 */

function saveTargetConfig(payload) {
  if (!payload || !payload.periode) throw new Error('Periode target wajib diisi (YYYY-MM).');
  const storeTarget = parseIdNumber_(payload.storeTarget);
  const opDays = parseIdNumber_(payload.operationalDays);
  const holidays = parseIdNumber_(payload.holidays);
  if (storeTarget <= 0) throw new Error('Target bulanan harus lebih besar dari 0.');
  if (opDays <= 0 || opDays > 31) throw new Error('Hari operasional harus antara 1 s.d. 31.');

  ensureSupportingSheets_();
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.TARGET);
  const histSheet = ss.getSheetByName(CONFIG.SHEETS.TARGET_HISTORY);
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  const user = getCurrentUserEmail_();

  const data = sheet.getDataRange().getValues();
  let foundRow = -1;
  let oldTarget = 0;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][1]).trim() === String(payload.periode).trim()) {
      foundRow = r + 1;
      oldTarget = parseIdNumber_(data[r][2]);
      break;
    }
  }

  const rowValues = [
    foundRow > 0 ? data[foundRow - 1][0] : 'TGT-' + payload.periode,
    String(payload.periode).trim(),
    storeTarget,
    opDays,
    holidays,
    String(payload.notes || ''),
    user,
    nowStr
  ];

  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  histSheet.appendRow([
    'TH-' + Date.now(),
    String(payload.periode).trim(),
    oldTarget,
    storeTarget,
    opDays,
    user,
    nowStr,
    String(payload.reason || 'Pembaruan target dari Dashboard')
  ]);

  // Sinkronkan target nominal staff aktif berdasarkan bobot jika diminta
  if (payload.syncStaffTargets) {
    const staffSheet = ss.getSheetByName(CONFIG.SHEETS.STAFF);
    const sData = staffSheet.getDataRange().getValues();
    if (sData.length > 1) {
      for (let r = 1; r < sData.length; r++) {
        const weight = parseIdNumber_(sData[r][5]);
        if (weight > 0) {
          sData[r][6] = Math.round(storeTarget * (weight / 100));
          sData[r][9] = nowStr;
        }
      }
      staffSheet.getRange(1, 1, sData.length, sData[0].length).setValues(sData);
    }
  }

  return { success: true, message: 'Target periode ' + payload.periode + ' berhasil disimpan.' };
}

function saveStaffMember(payload) {
  if (!payload || !String(payload.nama || '').trim()) {
    throw new Error('Nama staff wajib diisi.');
  }
  ensureSupportingSheets_();
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.STAFF);
  const data = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  const id = String(payload.id || '').trim() || ('STF-' + Date.now().toString().slice(-6));
  const rowVals = [
    id,
    String(payload.nik || '').trim(),
    String(payload.nama).trim(),
    String(payload.posisi || 'ERO').trim(),
    payload.status === 'Nonaktif' ? 'Nonaktif' : 'Aktif',
    parseIdNumber_(payload.weight),
    parseIdNumber_(payload.target),
    String(payload.photoUrl || '').trim(),
    String(payload.email || '').trim(),
    nowStr
  ];

  let foundRow = -1;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === id) {
      foundRow = r + 1;
      break;
    }
  }

  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, rowVals.length).setValues([rowVals]);
  } else {
    sheet.appendRow(rowVals);
  }

  return { success: true, id: id, message: 'Data staff "' + rowVals[2] + '" berhasil disimpan.' };
}

function deleteStaffMember(staffId) {
  if (!staffId) throw new Error('Staff ID tidak valid.');
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.STAFF);
  if (!sheet) throw new Error('Sheet Staff tidak ditemukan.');
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === String(staffId).trim()) {
      sheet.deleteRow(r + 1);
      return { success: true, message: 'Staff berhasil dihapus.' };
    }
  }
  throw new Error('Staff dengan ID "' + staffId + '" tidak ditemukan.');
}

function uploadStaffPhoto(payload) {
  if (!payload || !payload.staffId || !payload.base64Data) {
    throw new Error('Data foto tidak lengkap.');
  }
  const allowedMimes = ['image/jpeg', 'image/png', 'image/webp'];
  const mimeType = String(payload.mimeType || 'image/jpeg');
  if (allowedMimes.indexOf(mimeType) === -1) {
    throw new Error('Format foto harus JPG, PNG, atau WEBP.');
  }

  const bytes = Utilities.base64Decode(payload.base64Data);
  if (bytes.length > CONFIG.MAX_UPLOAD_IMAGE_BYTES) {
    throw new Error('Ukuran foto melebihi batas maksimal 3 MB.');
  }

  const rootFolder = getOrCreateDriveFolder_(null, CONFIG.DRIVE_FOLDER_NAME);
  const photoFolder = getOrCreateDriveFolder_(rootFolder, CONFIG.PHOTO_SUBFOLDER_NAME);
  const ext = mimeType.split('/')[1] === 'png' ? 'png' : (mimeType.split('/')[1] === 'webp' ? 'webp' : 'jpg');
  const fileName = 'staff_' + payload.staffId + '_' + Date.now() + '.' + ext;
  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const file = photoFolder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const photoUrl = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w400';

  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.STAFF);
  const data = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === String(payload.staffId).trim()) {
      sheet.getRange(r + 1, 8).setValue(photoUrl);
      sheet.getRange(r + 1, 10).setValue(nowStr);
      break;
    }
  }

  return { success: true, photoUrl: photoUrl, message: 'Foto staff berhasil diupload ke Google Drive.' };
}

function saveStockItem(payload) {
  if (!payload || !String(payload.sku || '').trim() || !String(payload.productName || '').trim()) {
    throw new Error('SKU dan Nama Produk wajib diisi.');
  }
  ensureSupportingSheets_();
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.STOCK);
  const data = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  const sku = String(payload.sku).trim();
  const rowVals = [
    sku,
    String(payload.productName).trim(),
    String(payload.category || 'Lainnya').trim(),
    Math.max(0, parseIdNumber_(payload.currentStock)),
    Math.max(0, parseIdNumber_(payload.minStock)),
    Math.max(1, parseIdNumber_(payload.targetDos) || 21),
    nowStr
  ];

  let foundRow = -1;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === sku) {
      foundRow = r + 1;
      break;
    }
  }
  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, rowVals.length).setValues([rowVals]);
  } else {
    sheet.appendRow(rowVals);
  }
  return { success: true, message: 'Data stok SKU "' + sku + '" berhasil disimpan.' };
}

function deleteStockItem(sku) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.STOCK);
  if (!sheet) throw new Error('Sheet Stock tidak ditemukan.');
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === String(sku).trim()) {
      sheet.deleteRow(r + 1);
      return { success: true, message: 'Item stok berhasil dihapus.' };
    }
  }
  throw new Error('SKU tidak ditemukan.');
}

function saveAppSettings(payload) {
  if (!payload) throw new Error('Payload pengaturan kosong.');
  ensureSupportingSheets_();
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.SETTINGS);
  const data = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  const keys = Object.keys(payload);
  keys.forEach(k => {
    let updated = false;
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][0]).trim() === k) {
        data[r][1] = String(payload[k]);
        data[r][3] = nowStr;
        updated = true;
        break;
      }
    }
    if (!updated) {
      sheet.appendRow([k, String(payload[k]), '', nowStr]);
    }
  });
  if (data.length > 1) {
    sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
  }
  return { success: true, message: 'Pengaturan sistem berhasil disimpan.' };
}

/**
 * Import data tervalidasi dari Excel (mendukung mode 'append' & 'replace')
 */
function importExcelData(payload) {
  if (!payload || !payload.targetSheet || !Array.isArray(payload.rows) || payload.rows.length === 0) {
    throw new Error('Data import kosong atau target sheet tidak valid.');
  }

  const targetSheetName = payload.targetSheet;
  const allowedTargets = [CONFIG.SHEETS.SALES, CONFIG.SHEETS.PAYMENT, CONFIG.SHEETS.STOCK];
  if (allowedTargets.indexOf(targetSheetName) === -1) {
    throw new Error('Target sheet tidak diizinkan: ' + targetSheetName);
  }

  const mode = payload.mode === 'replace' ? 'replace' : 'append';
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(targetSheetName);
  if (!sheet) throw new Error('Sheet "' + targetSheetName + '" tidak ditemukan.');

  const existingData = sheet.getDataRange().getValues();
  const headers = existingData[0].map(h => String(h || '').trim());
  const hMap = buildHeaderMap_(headers);

  // Jika mode replace, hapus baris lama (pertahankan header baris 1)
  if (mode === 'replace' && existingData.length > 1) {
    sheet.getRange(2, 1, existingData.length - 1, headers.length).clearContent();
  }

  // Bangun Set kunci duplikasi dari data existing (untuk mode append)
  const existingKeys = new Set();
  if (mode === 'append' && existingData.length > 1) {
    for (let r = 1; r < existingData.length; r++) {
      const key = buildDedupKey_(targetSheetName, existingData[r], hMap);
      if (key) existingKeys.add(key);
    }
  }

  const rowsToInsert = [];
  let skipped = 0;

  payload.rows.forEach(obj => {
    const mappedRow = headers.map(h => {
      const val = obj[h];
      return val !== undefined && val !== null ? val : '';
    });
    const key = buildDedupKey_(targetSheetName, mappedRow, hMap);
    if (mode === 'append' && key && existingKeys.has(key)) {
      skipped++;
    } else {
      if (key) existingKeys.add(key);
      rowsToInsert.push(mappedRow);
    }
  });

  if (rowsToInsert.length > 0) {
    const startRow = mode === 'replace' ? 2 : sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToInsert.length, headers.length).setValues(rowsToInsert);
  }

  // Catat ke Import History
  ensureSupportingSheets_();
  const histSheet = ss.getSheetByName(CONFIG.SHEETS.IMPORT_HISTORY);
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  histSheet.appendRow([
    'IMP-' + Date.now(),
    targetSheetName,
    String(payload.fileName || 'upload.xlsx'),
    mode,
    payload.rows.length,
    rowsToInsert.length,
    skipped,
    getCurrentUserEmail_(),
    nowStr
  ]);

  return {
    success: true,
    inserted: rowsToInsert.length,
    skipped: skipped,
    message: 'Import selesai: ' + rowsToInsert.length + ' baris ditambahkan, ' + skipped + ' duplikat dilewati.'
  };
}

function buildDedupKey_(sheetName, row, hMap) {
  if (sheetName === CONFIG.SHEETS.SALES) {
    const pos = String(getCol_(row, hMap, ['POS'])).trim();
    const mat = String(getCol_(row, hMap, ['Material'])).trim();
    const dt = parseDateIso_(getCol_(row, hMap, ['Order Date']));
    return pos ? (pos + '|' + mat + '|' + dt) : '';
  }
  if (sheetName === CONFIG.SHEETS.PAYMENT) {
    const pos = String(getCol_(row, hMap, ['POS Number / Order Number', 'POS'])).trim();
    const pay = String(getCol_(row, hMap, ['PAYMENT'])).trim();
    const t2 = String(getCol_(row, hMap, ['TYPE 2'])).trim();
    const amt = parseIdNumber_(getCol_(row, hMap, ['Amount main Issuer']));
    return pos ? (pos + '|' + pay + '|' + t2 + '|' + amt) : '';
  }
  if (sheetName === CONFIG.SHEETS.STOCK) {
    return String(getCol_(row, hMap, ['SKU'])).trim();
  }
  return '';
}
