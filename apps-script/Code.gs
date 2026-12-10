/**
 * Google Apps Script Backend Bridge — AI DocBuilder Al-Hawari
 * Mengelola penyimpanan file .docx, arsip Surat Masuk, arsip kop, dan Google Sheet master
 * di Google Drive (tuancraf1@gmail.com) dengan cache ID folder & eksekusi hemat kuota DriveApp.
 */

var BRIDGE_VERSION = '2026.12.10-storage-quota';

var DEFAULT_FOLDER_IDS = {
  ROOT: '19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw',
  DATABASE: '1ifQdDSke3-iVxkp3OT5He8Zji_zlJRg_',
  SURAT_KELUAR: '1rcaOdng-xgbJlbJ12gqawSLsWKFRrlz3',
  GUDANG_SURAT: '1bb7vlTvl31e3YDvoE0MlrNiX0NRkFVQ8',
  KOP_LOGO: '1odtooBDSXUnIn7BvR3Qjygg-7MkyveNA'
};

var MONTH_NAMES_ID = [
  '01_Januari', '02_Februari', '03_Maret', '04_April',
  '05_Mei', '06_Juni', '07_Juli', '08_Agustus',
  '09_September', '10_Oktober', '11_November', '12_Desember'
];

var SHEET_SPECS = {
  Surat_Keluar: [
    'ID', 'Tahun', 'No Urut', 'Kode Jenis', 'Nomor Surat',
    'Judul Surat', 'Perihal', 'Penerima / Atas Nama', 'Tanggal Surat',
    'Peran Penandatangan', 'Nama Penandatangan', 'Status QR', 'ID Verifikasi',
    'Dicatat Oleh', 'Waktu Catat', 'Drive File ID', 'Drive Link'
  ],
  Gudang_Surat: [
    'ID', 'Judul', 'Nomor Contoh', 'Kategori', 'Perihal',
    'Acuan AI', 'Diperbarui', 'Drive File ID', 'Drive Link'
  ],
  Log_Verifikasi: [
    'Waktu', 'Aksi', 'ID Verifikasi', 'Nomor Surat', 'Judul',
    'Status', 'Peran Sah', 'Oleh Akun', 'Keterangan'
  ],
  Kop_Galeri: [
    'ID', 'Nama Kop', 'Kategori', 'Drive Image ID', 'Drive Image Link', 'Diperbarui'
  ],
  Surat_Masuk: [
    'ID', 'Tahun', 'No Urut', 'Kode Surat', 'Nama / Judul Surat',
    'Nomor Asli', 'Asal / Pengirim', 'Tanggal Surat', 'Kategori',
    'Jenis Berkas', 'Nama File', 'Ukuran (Bytes)', 'Catatan',
    'Dicatat Oleh', 'Waktu Terima', 'Drive File ID', 'Drive Link'
  ],
  Gudang_Dokumen: [
    'ID', 'Tahun', 'No Urut', 'Kode Dokumen', 'Judul Dokumen',
    'Kategori', 'Folder', 'Jenis Berkas', 'Nama File', 'Ukuran (Bytes)',
    'Tag', 'Catatan', 'Diunggah Oleh', 'Waktu Unggah', 'Drive File ID', 'Drive Link'
  ]
};

function jsonOut(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function getScriptProp(key, fallback) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val ? String(val).trim() : (fallback || '');
}

function driveFolderUrlFromId(id) {
  return id ? ('https://drive.google.com/drive/folders/' + id) : '';
}

function driveFileUrlFromId(id) {
  return id ? ('https://drive.google.com/file/d/' + id + '/view') : '';
}

/**
 * Fungsi setup satu kali (otomatis dipanggil via clasp run / saat deploy)
 * untuk menyimpan secret & memastikan Google Sheet master siap.
 */
function configureBridgeProperties(secret, rootFolderId) {
  var props = PropertiesService.getScriptProperties();
  if (secret) props.setProperty('GAS_WEBHOOK_SECRET', String(secret).trim());
  if (rootFolderId) props.setProperty('DRIVE_ROOT_FOLDER_ID', String(rootFolderId).trim());
  var info = ensureDriveStructureAndSheet();
  return { ok: true, info: info };
}

function getOrCreateFolderByName(parentFolder, folderName) {
  var it = parentFolder.getFoldersByName(folderName);
  if (it.hasNext()) return it.next();
  return parentFolder.createFolder(folderName);
}

/**
 * Mengambil folder secara hemat kuota dengan menyimpan ID hasilnya ke PropertiesService & CacheService
 * agar request berikutnya cukup 1x getFolderById tanpa pencarian berulang.
 */
function resolveCachedFolder(props, propKey, defaultId, parentResolverFn, fallbackName, verifyNotTrashed) {
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) {}
  var propVal = props.getProperty(propKey);
  var cacheVal = cache ? cache.get('PROP_' + propKey) : '';
  var candidateId = String(cacheVal || propVal || defaultId || '').trim();

  if (candidateId) {
    try {
      var f = DriveApp.getFolderById(candidateId);
      if (f && (!verifyNotTrashed || !f.isTrashed())) {
        if (!propVal) props.setProperty(propKey, candidateId);
        if (cache && !cacheVal) cache.put('PROP_' + propKey, candidateId, 21600);
        return f;
      }
    } catch (e) {}
  }

  var parent = typeof parentResolverFn === 'function' ? parentResolverFn() : DriveApp.getRootFolder();
  var resolved = fallbackName ? getOrCreateFolderByName(parent, fallbackName) : DriveApp.getRootFolder();
  var resolvedId = resolved.getId();
  props.setProperty(propKey, resolvedId);
  if (cache) cache.put('PROP_' + propKey, resolvedId, 21600);
  return resolved;
}

function getRootFolderFast(props, verifyNotTrashed) {
  return resolveCachedFolder(
    props,
    'DRIVE_ROOT_FOLDER_ID',
    DEFAULT_FOLDER_IDS.ROOT,
    null,
    'Persuratan SMKS IT Al-Hawari',
    verifyNotTrashed
  );
}

function getSubFolderFast(props, propKey, defaultId, folderName, verifyNotTrashed) {
  return resolveCachedFolder(
    props,
    propKey,
    defaultId,
    function () { return getRootFolderFast(props, verifyNotTrashed); },
    folderName,
    verifyNotTrashed
  );
}

function resolveCachedChildFolder(props, parentFolder, parentId, childName) {
  var safeName = String(childName || '').replace(/[^a-zA-Z0-9_]/g, '_');
  var cacheKey = 'FLD_' + parentId + '_' + safeName;
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) {}

  var cachedId = (cache && cache.get(cacheKey)) || props.getProperty(cacheKey) || '';
  if (cachedId) {
    try {
      var existing = DriveApp.getFolderById(cachedId);
      if (existing) {
        if (cache) cache.put(cacheKey, cachedId, 21600);
        return { folder: existing, id: cachedId };
      }
    } catch (e) {}
  }

  var child = getOrCreateFolderByName(parentFolder, childName);
  var childId = child.getId();
  try { props.setProperty(cacheKey, childId); } catch (e) {}
  if (cache) cache.put(cacheKey, childId, 21600);
  return { folder: child, id: childId };
}

function resolveOutgoingMonthFolder(parentFolder, parentFolderId, yearVal, dateIsoOrText, props) {
  var y = String(yearVal || new Date().getFullYear()).replace(/[^0-9]/g, '').slice(0, 4) || String(new Date().getFullYear());
  var mIdx = new Date().getMonth();
  if (dateIsoOrText) {
    var d = new Date(dateIsoOrText);
    if (!isNaN(d.getTime())) mIdx = d.getMonth();
  }
  var monthName = MONTH_NAMES_ID[mIdx] || MONTH_NAMES_ID[0];

  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) {}
  var directKey = 'YM_' + parentFolderId + '_' + y + '_' + monthName;
  var directId = (cache && cache.get(directKey)) || props.getProperty(directKey) || '';
  if (directId) {
    try {
      var directFolder = DriveApp.getFolderById(directId);
      if (directFolder) {
        if (cache) cache.put(directKey, directId, 21600);
        return { folder: directFolder, id: directId, url: driveFolderUrlFromId(directId) };
      }
    } catch (e) {}
  }

  var yearRes = resolveCachedChildFolder(props, parentFolder, parentFolderId, y);
  var monthRes = resolveCachedChildFolder(props, yearRes.folder, yearRes.id, monthName);
  try { props.setProperty(directKey, monthRes.id); } catch (e) {}
  if (cache) cache.put(directKey, monthRes.id, 21600);
  return { folder: monthRes.folder, id: monthRes.id, url: driveFolderUrlFromId(monthRes.id) };
}

function ensureSingleSheetTab(ss, name) {
  var headers = SHEET_SPECS[name];
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (headers && sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#156c3b')
      .setFontColor('#ffffff');
  }
  return sheet;
}

function getSpreadsheetFast(props) {
  var sheetId = props.getProperty('MASTER_SHEET_ID');
  var ss = null;
  if (sheetId) {
    try {
      ss = SpreadsheetApp.openById(sheetId);
    } catch (e) {
      ss = null;
    }
  }
  if (!ss) {
    var dbFolder = getSubFolderFast(props, 'DRIVE_DB_FOLDER_ID', DEFAULT_FOLDER_IDS.DATABASE, '00_Database_Persuratan', false);
    var existingSheets = dbFolder.getFilesByName('DB_Persuratan_SMKS_IT_AlHawari');
    if (existingSheets.hasNext()) {
      ss = SpreadsheetApp.openById(existingSheets.next().getId());
    } else {
      ss = SpreadsheetApp.create('DB_Persuratan_SMKS_IT_AlHawari');
      DriveApp.getFileById(ss.getId()).moveTo(dbFolder);
    }
    props.setProperty('MASTER_SHEET_ID', ss.getId());
  }
  return ss;
}

function ensureSheetTabs(ss) {
  var names = Object.keys(SHEET_SPECS);
  for (var i = 0; i < names.length; i++) {
    ensureSingleSheetTab(ss, names[i]);
  }
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() <= 1) {
    try { ss.deleteSheet(defaultSheet); } catch (e) {}
  }
}

function ensureDriveStructureAndSheet() {
  var props = PropertiesService.getScriptProperties();
  var rootFolder = getRootFolderFast(props, true);
  var dbFolder = getSubFolderFast(props, 'DRIVE_DB_FOLDER_ID', DEFAULT_FOLDER_IDS.DATABASE, '00_Database_Persuratan', true);
  var outFolder = getSubFolderFast(props, 'DRIVE_OUTGOING_FOLDER_ID', DEFAULT_FOLDER_IDS.SURAT_KELUAR, '01_Surat_Keluar', true);
  var vaultFolder = getSubFolderFast(props, 'DRIVE_VAULT_FOLDER_ID', DEFAULT_FOLDER_IDS.GUDANG_SURAT, '02_Gudang_Surat_Template', true);
  var kopFolder = getSubFolderFast(props, 'DRIVE_KOP_FOLDER_ID', DEFAULT_FOLDER_IDS.KOP_LOGO, '03_Kop_dan_Logo', true);
  var incomingFolder = getSubFolderFast(props, 'DRIVE_INCOMING_FOLDER_ID', '', '04_Surat_Masuk', true);
  var generalDocsFolder = getSubFolderFast(props, 'DRIVE_GENERAL_DOCS_FOLDER_ID', '', '05_Gudang_Dokumen', true);

  var ss = getSpreadsheetFast(props);
  ensureSheetTabs(ss);

  var rootId = rootFolder.getId();
  var sheetId = ss.getId();
  return {
    rootFolderId: rootId,
    rootFolderUrl: driveFolderUrlFromId(rootId),
    dbFolderId: dbFolder.getId(),
    outgoingFolderId: outFolder.getId(),
    vaultFolderId: vaultFolder.getId(),
    kopFolderId: kopFolder.getId(),
    incomingFolderId: incomingFolder.getId(),
    generalDocsFolderId: generalDocsFolder.getId(),
    sheetId: sheetId,
    sheetUrl: ss.getUrl(),
    rootFolder: rootFolder,
    dbFolder: dbFolder,
    outFolder: outFolder,
    vaultFolder: vaultFolder,
    kopFolder: kopFolder,
    incomingFolder: incomingFolder,
    generalDocsFolder: generalDocsFolder,
    spreadsheet: ss
  };
}

function upsertSheetRow(sheet, idValue, rowArray) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var r = 0; r < ids.length; r++) {
      if (String(ids[r][0]) === String(idValue)) {
        sheet.getRange(r + 2, 1, 1, rowArray.length).setValues([rowArray]);
        return;
      }
    }
  }
  sheet.appendRow(rowArray);
}

function upsertDriveFile(folder, fileName, bytesOrText, mimeType, existingFileId) {
  var blob = Utilities.newBlob(bytesOrText, mimeType, fileName);

  if (existingFileId) {
    try {
      DriveApp.getFileById(existingFileId).setTrashed(true);
    } catch (e) {}
  } else {
    var existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      try { existing.next().setTrashed(true); } catch (e) {}
    }
  }

  var created = folder.createFile(blob);
  var fileId = created.getId();
  return {
    id: fileId,
    name: fileName,
    url: driveFileUrlFromId(fileId),
    downloadUrl: 'https://drive.google.com/uc?export=download&id=' + fileId
  };
}

function sanitizeFileSlug(value, fallback) {
  var cleaned = String(value || fallback || 'dokumen')
    .replace(/[^a-zA-Z0-9_\-\s]/g, '')
    .trim()
    .replace(/\s+/g, '_')
    .slice(0, 48);
  return cleaned || 'dokumen';
}

function getDriveStorageQuotaSafe() {
  var accountEmail = '';
  try {
    accountEmail = String(Session.getEffectiveUser().getEmail() || '').trim();
  } catch (e) {}

  var limitBytes = 0;
  var usedBytes = 0;
  var source = 'drive_app';

  try {
    limitBytes = Number(DriveApp.getStorageLimit()) || 0;
    usedBytes = Number(DriveApp.getStorageUsed()) || 0;
  } catch (e) {}

  // Fallback Drive REST v3 untuk akun Google Workspace pooled storage bila DriveApp.getStorageLimit() <= 0
  if (!(limitBytes > 0)) {
    try {
      var token = ScriptApp.getOAuthToken();
      if (token) {
        var aboutRes = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=storageQuota,user', {
          method: 'get',
          headers: { Authorization: 'Bearer ' + token },
          muteHttpExceptions: true
        });
        if (aboutRes && aboutRes.getResponseCode && aboutRes.getResponseCode() === 200) {
          var aboutJson = JSON.parse(aboutRes.getContentText() || '{}');
          var sq = aboutJson && aboutJson.storageQuota ? aboutJson.storageQuota : {};
          var v3Limit = Number(sq.limit) || 0;
          var v3Used = Number(sq.usage) || Number(sq.usageInDrive) || 0;
          if (v3Limit > 0) {
            limitBytes = v3Limit;
            usedBytes = v3Used;
            source = 'drive_v3_about';
          }
          if (!accountEmail && aboutJson && aboutJson.user && aboutJson.user.emailAddress) {
            accountEmail = String(aboutJson.user.emailAddress).trim();
          }
        }
      }
    } catch (e) {}
  }

  var safeLimit = limitBytes > 0 ? limitBytes : 0;
  var safeUsed = usedBytes > 0 ? usedBytes : 0;
  var freeBytes = safeLimit > 0 ? Math.max(0, safeLimit - safeUsed) : 0;

  return {
    limitBytes: safeLimit,
    usedBytes: safeUsed,
    freeBytes: freeBytes,
    accountEmail: accountEmail,
    source: source,
    fetchedAt: new Date().toISOString()
  };
}

function doGet(e) {
  var secretConfigured = Boolean(getScriptProp('GAS_WEBHOOK_SECRET', ''));
  return jsonOut({
    ok: true,
    service: 'AI DocBuilder SMKS IT Al-Hawari — Drive Backend',
    version: BRIDGE_VERSION,
    secretConfigured: secretConfigured,
    timestamp: new Date().toISOString()
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = String(body.action || 'ping').trim();
    var props = PropertiesService.getScriptProperties();

    // Setup satu kali jika GAS_WEBHOOK_SECRET belum pernah diinisialisasi
    if (action === 'initialize_bridge') {
      var existingSecret = props.getProperty('GAS_WEBHOOK_SECRET');
      if (existingSecret) {
        return jsonOut({ ok: false, status: 403, error: 'Bridge sudah diinisialisasi sebelumnya.' });
      }
      var incomingSecret = String(body.secret || '').trim();
      var incomingRoot = String(body.rootFolderId || '').trim();
      if (incomingSecret.length < 32 || incomingRoot !== DEFAULT_FOLDER_IDS.ROOT) {
        return jsonOut({ ok: false, status: 400, error: 'Parameter inisialisasi bridge tidak valid.' });
      }
      props.setProperty('GAS_WEBHOOK_SECRET', incomingSecret);
      props.setProperty('DRIVE_ROOT_FOLDER_ID', incomingRoot);
      var initCtx = ensureDriveStructureAndSheet();
      return jsonOut({
        ok: true,
        action: 'initialize_bridge',
        version: BRIDGE_VERSION,
        rootFolderId: initCtx.rootFolderId,
        rootFolderUrl: initCtx.rootFolderUrl,
        sheetId: initCtx.sheetId,
        sheetUrl: initCtx.sheetUrl,
        syncedAt: new Date().toISOString()
      });
    }

    var expectedSecret = getScriptProp('GAS_WEBHOOK_SECRET', '');
    if (!expectedSecret || String(body.secret || '') !== expectedSecret) {
      return jsonOut({ ok: false, status: 403, error: 'Unauthorized: secret bridge Google Drive tidak cocok.' });
    }

    if (action === 'ping' || action === 'setup') {
      var ctx = ensureDriveStructureAndSheet();
      return jsonOut({
        ok: true,
        action: action,
        version: BRIDGE_VERSION,
        rootFolderId: ctx.rootFolderId,
        rootFolderUrl: ctx.rootFolderUrl,
        sheetId: ctx.sheetId,
        sheetUrl: ctx.sheetUrl,
        storageQuota: getDriveStorageQuotaSafe(),
        timestamp: new Date().toISOString()
      });
    }

    if (action === 'get_storage_quota') {
      return jsonOut({
        ok: true,
        action: 'get_storage_quota',
        version: BRIDGE_VERSION,
        storageQuota: getDriveStorageQuotaSafe(),
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'delete_incoming') {
      if (body.driveFileId) {
        try { DriveApp.getFileById(String(body.driveFileId)).setTrashed(true); } catch (delErr) {}
      }
      return jsonOut({ ok: true, syncedAt: new Date().toISOString() });
    }

    if (action === 'update_outgoing_status') {
      var ssSt = getSpreadsheetFast(props);
      var upd = body.item || {};
      var sheetSt = ensureSingleSheetTab(ssSt, 'Surat_Keluar');
      upsertSheetRow(sheetSt, upd.id || upd.verificationId, [
        String(upd.id || ''),
        String(upd.year || ''),
        Number(upd.sequenceNumber || 0),
        String(upd.typeCode || 'DINAS'),
        String(upd.nomorSurat || '-'),
        String(upd.title || '-'),
        String(upd.perihal || '-'),
        String(upd.recipientName || '-'),
        String(upd.tanggalSurat || '-'),
        String(upd.signerRole || 'kepala_sekolah'),
        String(upd.signerName || '-'),
        String(upd.verificationStatus || 'unverified').toUpperCase(),
        String(upd.verificationId || '-'),
        String(upd.recordedBy || '-'),
        String(upd.recordedAt || ''),
        String(upd.driveDocxFileId || upd.driveJsonFileId || ''),
        String(upd.driveDocxUrl || upd.driveJsonUrl || '')
      ]);
      var logSt = ensureSingleSheetTab(ssSt, 'Log_Verifikasi');
      logSt.appendRow([
        new Date().toISOString(),
        String(body.statusAction || 'UBAH_STATUS'),
        String(upd.verificationId || ''),
        String(upd.nomorSurat || '-'),
        String(upd.title || '-'),
        String(upd.verificationStatus || '').toUpperCase(),
        String(upd.signerRole || ''),
        String(body.actorUsername || '-'),
        String(upd.revokedReason || body.note || '')
      ]);
      return jsonOut({ ok: true, sheetUrl: ssSt.getUrl(), syncedAt: new Date().toISOString() });
    }

    if (action === 'archive_outgoing') {
      var item = body.item || {};
      var outRoot = getSubFolderFast(props, 'DRIVE_OUTGOING_FOLDER_ID', DEFAULT_FOLDER_IDS.SURAT_KELUAR, '01_Surat_Keluar', false);
      var outTarget = resolveOutgoingMonthFolder(outRoot, outRoot.getId(), item.year, item.recordedAt || item.authorizedAt, props);
      var seqPad = String(item.sequenceNumber || 0);
      while (seqPad.length < 3) seqPad = '0' + seqPad;
      var baseSlug = seqPad + '_' + sanitizeFileSlug(item.typeCode || 'SURAT', 'SURAT') + '_' + sanitizeFileSlug(item.recipientName || item.title, 'Dokumen');

      var docxResult = null;
      if (body.docxBase64) {
        var docxBytes = Utilities.base64Decode(String(body.docxBase64));
        docxResult = upsertDriveFile(
          outTarget.folder,
          baseSlug + '.docx',
          docxBytes,
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          item.driveDocxFileId || ''
        );
      }

      var pdfResult = null;
      if (body.pdfBase64) {
        var pdfBytes = Utilities.base64Decode(String(body.pdfBase64));
        pdfResult = upsertDriveFile(
          outTarget.folder,
          baseSlug + '.pdf',
          pdfBytes,
          'application/pdf',
          item.drivePdfFileId || ''
        );
      }

      var snapshotCopy = JSON.parse(JSON.stringify(item));
      delete snapshotCopy.manageToken;
      var jsonResult = upsertDriveFile(
        outTarget.folder,
        baseSlug + '.json',
        JSON.stringify(snapshotCopy, null, 2),
        'application/json',
        item.driveJsonFileId || ''
      );

      var primaryFileRes = pdfResult || docxResult || jsonResult;
      var ssOut = getSpreadsheetFast(props);
      var sheetOut = ensureSingleSheetTab(ssOut, 'Surat_Keluar');
      upsertSheetRow(sheetOut, item.id || baseSlug, [
        String(item.id || ''),
        String(item.year || ''),
        Number(item.sequenceNumber || 0),
        String(item.typeCode || 'DINAS'),
        String(item.nomorSurat || '-'),
        String(item.title || '-'),
        String(item.perihal || '-'),
        String(item.recipientName || '-'),
        String(item.tanggalSurat || '-'),
        String(item.signerRole || 'kepala_sekolah'),
        String(item.signerName || '-'),
        String(item.verificationStatus || 'unverified').toUpperCase(),
        String(item.verificationId || '-'),
        String(item.recordedBy || body.actorUsername || '-'),
        String(item.recordedAt || new Date().toISOString()),
        primaryFileRes ? primaryFileRes.id : (item.drivePdfFileId || item.driveDocxFileId || ''),
        primaryFileRes ? primaryFileRes.url : (item.drivePdfUrl || item.driveDocxUrl || '')
      ]);

      if (item.verificationId) {
        var logSheet = ensureSingleSheetTab(ssOut, 'Log_Verifikasi');
        logSheet.appendRow([
          new Date().toISOString(),
          'CATAT / ARSIP',
          String(item.verificationId || ''),
          String(item.nomorSurat || '-'),
          String(item.title || '-'),
          String(item.verificationStatus || 'sah').toUpperCase(),
          String(item.signerRole || 'kepala_sekolah'),
          String(item.authorizedBy || body.actorUsername || '-'),
          String(item.delegatedNote || '')
        ]);
      }

      return jsonOut({
        ok: true,
        driveDocxFileId: docxResult ? docxResult.id : (item.driveDocxFileId || ''),
        driveDocxUrl: docxResult ? docxResult.url : (item.driveDocxUrl || ''),
        drivePdfFileId: pdfResult ? pdfResult.id : (item.drivePdfFileId || ''),
        drivePdfUrl: pdfResult ? pdfResult.url : (item.drivePdfUrl || ''),
        driveJsonFileId: jsonResult.id,
        driveJsonUrl: jsonResult.url,
        driveFolderUrl: outTarget.url,
        sheetUrl: ssOut.getUrl(),
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'archive_vault') {
      var vItem = body.item || {};
      var vaultFolder = getSubFolderFast(props, 'DRIVE_VAULT_FOLDER_ID', DEFAULT_FOLDER_IDS.GUDANG_SURAT, '02_Gudang_Surat_Template', false);
      var vSlug = sanitizeFileSlug(vItem.title || vItem.id, 'Template_Surat') + '_' + String(vItem.id || '').slice(-6);
      var vDocxRes = null;
      if (body.docxBase64) {
        var vBytes = Utilities.base64Decode(String(body.docxBase64));
        vDocxRes = upsertDriveFile(
          vaultFolder,
          vSlug + '.docx',
          vBytes,
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          vItem.driveFileId || ''
        );
      }
      var vJsonRes = upsertDriveFile(
        vaultFolder,
        vSlug + '.json',
        JSON.stringify(vItem, null, 2),
        'application/json',
        ''
      );
      var ssVault = getSpreadsheetFast(props);
      var sheetVault = ensureSingleSheetTab(ssVault, 'Gudang_Surat');
      upsertSheetRow(sheetVault, vItem.id || vSlug, [
        String(vItem.id || ''),
        String(vItem.title || 'Template'),
        String(vItem.nomorSurat || '-'),
        String(vItem.category || 'Lainnya'),
        String(vItem.perihal || '-'),
        vItem.isAiReference !== false ? 'AKTIF' : 'NONAKTIF',
        new Date().toISOString(),
        vDocxRes ? vDocxRes.id : vJsonRes.id,
        vDocxRes ? vDocxRes.url : vJsonRes.url
      ]);
      return jsonOut({
        ok: true,
        driveFileId: vDocxRes ? vDocxRes.id : vJsonRes.id,
        driveUrl: vDocxRes ? vDocxRes.url : vJsonRes.url,
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'archive_kop') {
      var kop = body.item || {};
      var kopRes = null;
      if (kop.dataUrl && String(kop.dataUrl).indexOf('base64,') !== -1) {
        var kopFolder = getSubFolderFast(props, 'DRIVE_KOP_FOLDER_ID', DEFAULT_FOLDER_IDS.KOP_LOGO, '03_Kop_dan_Logo', false);
        var parts = String(kop.dataUrl).split('base64,');
        var mimeMatch = parts[0].match(/data:([^;]+);/);
        var mime = mimeMatch ? mimeMatch[1] : 'image/png';
        var ext = mime.indexOf('jpeg') !== -1 || mime.indexOf('jpg') !== -1 ? '.jpg' : '.png';
        var kBytes = Utilities.base64Decode(parts[1]);
        kopRes = upsertDriveFile(
          kopFolder,
          sanitizeFileSlug(kop.name || kop.id, 'kop_surat') + ext,
          kBytes,
          mime,
          kop.driveFileId || ''
        );
        var ssKop = getSpreadsheetFast(props);
        var sheetKop = ensureSingleSheetTab(ssKop, 'Kop_Galeri');
        upsertSheetRow(sheetKop, kop.id || kop.name, [
          String(kop.id || ''),
          String(kop.name || 'Kop Surat'),
          String(kop.category || 'Kustom'),
          kopRes.id,
          kopRes.url,
          new Date().toISOString()
        ]);
      }
      return jsonOut({
        ok: true,
        driveFileId: kopRes ? kopRes.id : '',
        driveUrl: kopRes ? kopRes.url : '',
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'backup_snapshot') {
      var snapshotPayload = body.snapshot || {};
      var dbFolder = getSubFolderFast(props, 'DRIVE_DB_FOLDER_ID', DEFAULT_FOLDER_IDS.DATABASE, '00_Database_Persuratan', false);
      var backupRes = upsertDriveFile(
        dbFolder,
        'workspace_backup_latest.json',
        JSON.stringify(snapshotPayload, null, 2),
        'application/json',
        ''
      );
      var ssBk = getSpreadsheetFast(props);
      return jsonOut({
        ok: true,
        backupFileId: backupRes.id,
        backupFileUrl: backupRes.url,
        rootFolderUrl: driveFolderUrlFromId(getScriptProp('DRIVE_ROOT_FOLDER_ID', DEFAULT_FOLDER_IDS.ROOT)),
        sheetUrl: ssBk.getUrl(),
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'archive_incoming') {
      var inItem = body.item || {};
      var incomingFolder = getSubFolderFast(props, 'DRIVE_INCOMING_FOLDER_ID', '', '04_Surat_Masuk', false);
      var inTarget = resolveOutgoingMonthFolder(incomingFolder, incomingFolder.getId(), inItem.year, inItem.receivedAt || inItem.createdAt, props);
      var inMime = String(body.mimeType || inItem.mimeType || 'application/octet-stream');
      var kodeSlug = sanitizeFileSlug(inItem.kodeSurat || 'SM', 'SM');
      var namaSlug = sanitizeFileSlug(inItem.namaSurat || 'Surat_Masuk', 'Surat_Masuk');
      var origName = String(body.fileName || inItem.fileName || '');
      var extMatch = origName.match(/(\.[a-zA-Z0-9]{2,5})$/);
      var ext = extMatch ? extMatch[1].toLowerCase() : (inMime.indexOf('pdf') !== -1 ? '.pdf' : (inMime.indexOf('png') !== -1 ? '.png' : '.jpg'));
      var inFileName = kodeSlug + '_' + namaSlug + ext;

      var inBytes = Utilities.base64Decode(String(body.fileBase64 || ''));
      var inRes = upsertDriveFile(inTarget.folder, inFileName, inBytes, inMime, inItem.driveFileId || '');

      var ssIn = getSpreadsheetFast(props);
      var sheetIn = ensureSingleSheetTab(ssIn, 'Surat_Masuk');
      upsertSheetRow(sheetIn, inItem.id || inFileName, [
        String(inItem.id || ''),
        String(inItem.year || ''),
        Number(inItem.sequenceNumber || 0),
        String(inItem.kodeSurat || '-'),
        String(inItem.namaSurat || '-'),
        String(inItem.nomorSuratAsli || '-'),
        String(inItem.pengirim || '-'),
        String(inItem.tanggalSurat || '-'),
        String(inItem.kategori || 'Lainnya'),
        String(inItem.fileKind || 'image'),
        inRes.name,
        Number(inItem.fileSizeBytes || 0),
        String(inItem.catatan || ''),
        String(inItem.createdBy || body.actorUsername || '-'),
        String(inItem.receivedAt || new Date().toISOString()),
        inRes.id,
        inRes.url
      ]);

      return jsonOut({
        ok: true,
        version: BRIDGE_VERSION,
        driveFileId: inRes.id,
        driveUrl: inRes.url,
        driveDownloadUrl: inRes.downloadUrl,
        driveFolderUrl: inTarget.url,
        rootFolderUrl: driveFolderUrlFromId(getScriptProp('DRIVE_ROOT_FOLDER_ID', DEFAULT_FOLDER_IDS.ROOT)),
        sheetUrl: ssIn.getUrl(),
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'archive_general_doc') {
      var docItem = body.item || {};
      var gdFolder = getSubFolderFast(props, 'DRIVE_GENERAL_DOCS_FOLDER_ID', '', '05_Gudang_Dokumen', false);
      var subLabel = String(docItem.folder || docItem.kategori || docItem.year || 'Umum').trim();
      var gdSubSlug = sanitizeFileSlug(subLabel, 'Umum');
      var gdTargetFolder = resolveCachedFolder(
        props,
        'FLD_GD_' + gdSubSlug,
        '',
        function () { return gdFolder; },
        gdSubSlug,
        false
      );
      var gdMime = String(body.mimeType || docItem.mimeType || 'application/octet-stream');
      var gdCodeSlug = sanitizeFileSlug(docItem.kodeDokumen || 'DOK', 'DOK');
      var gdTitleSlug = sanitizeFileSlug(docItem.judul || 'Dokumen', 'Dokumen');
      var gdOrigName = String(body.fileName || docItem.fileName || '');
      var gdExtMatch = gdOrigName.match(/(\.[a-zA-Z0-9]{2,5})$/);
      var gdExt = gdExtMatch ? gdExtMatch[1].toLowerCase() : '.pdf';
      var gdFileName = gdCodeSlug + '_' + gdTitleSlug + gdExt;

      var gdBytes = Utilities.base64Decode(String(body.fileBase64 || ''));
      var gdRes = upsertDriveFile(gdTargetFolder, gdFileName, gdBytes, gdMime, docItem.driveFileId || '');

      var ssGd = getSpreadsheetFast(props);
      var sheetGd = ensureSingleSheetTab(ssGd, 'Gudang_Dokumen');
      var tagText = Array.isArray(docItem.tags) ? docItem.tags.join(', ') : String(docItem.tags || '');
      upsertSheetRow(sheetGd, docItem.id || gdFileName, [
        String(docItem.id || ''),
        String(docItem.year || ''),
        Number(docItem.sequenceNumber || 0),
        String(docItem.kodeDokumen || '-'),
        String(docItem.judul || '-'),
        String(docItem.kategori || 'Umum / Lainnya'),
        String(docItem.folder || '-'),
        String(docItem.fileKind || 'pdf'),
        gdRes.name,
        Number(docItem.fileSizeBytes || 0),
        tagText,
        String(docItem.catatan || ''),
        String(docItem.createdByName || docItem.createdBy || body.actorUsername || '-'),
        String(docItem.uploadedAt || new Date().toISOString()),
        gdRes.id,
        gdRes.url
      ]);

      return jsonOut({
        ok: true,
        version: BRIDGE_VERSION,
        driveFileId: gdRes.id,
        driveUrl: gdRes.url,
        driveDownloadUrl: gdRes.downloadUrl,
        driveFolderUrl: driveFolderUrlFromId(gdTargetFolder.getId()),
        rootFolderUrl: driveFolderUrlFromId(getScriptProp('DRIVE_ROOT_FOLDER_ID', DEFAULT_FOLDER_IDS.ROOT)),
        sheetUrl: ssGd.getUrl(),
        storageQuota: getDriveStorageQuotaSafe(),
        syncedAt: new Date().toISOString()
      });
    }

    if (action === 'delete_general_doc') {
      var delId = String(body.driveFileId || '').trim();
      if (delId) {
        try { DriveApp.getFileById(delId).setTrashed(true); } catch (e) {}
      }
      return jsonOut({
        ok: true,
        deletedDriveFileId: delId,
        storageQuota: getDriveStorageQuotaSafe()
      });
    }

    return jsonOut({ ok: false, error: 'Aksi tidak dikenali: ' + action });
  } catch (err) {
    var msg = String(err && err.message ? err.message : err);
    var isQuota = /limit exceeded|service invoked too many times|quota|rate limit/i.test(msg);
    return jsonOut({
      ok: false,
      quotaExceeded: isQuota,
      error: msg
    });
  } finally {
    lock.releaseLock();
  }
}
