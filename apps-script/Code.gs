const SPREADSHEET_ID = '1NU-3jH-VozO7Nq60Dm8YmBFRlUuUgB0pu4AIZoPc8F0';
const BACKEND_VERSION = 3;
const EXPECTED_TEACHER_PIN_HASH = 'f173cdd5dc0e80d1d8302c1cf349ddba74b423eee33dddb147c627a847c07dca';
const RECORD_HEADERS = ['ID', 'กลุ่ม', 'โซน', 'ชื่อพรรณไม้', 'จำนวน', 'ลักษณะวิสัย', 'ละติจูด', 'ลองจิจูด', 'แสงแดด', 'ดิน', 'ข้อสังเกต', 'วันเวลา', 'รูปภาพ'];
const PHOTO_CHUNK_SIZE = 45000;

function doGet(e) {
  const params = (e && e.parameter) || {};
  try {
    if (params.action === 'ui') {
      return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle('PTSS Plant GIS by Mr.Thaksin')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
    if (params.action === 'getGroups') {
      return jsonOut_(getGroupsOnly_(params.spreadsheetId));
    }
    if (params.action === 'getPhotos') {
      return jsonOut_(getPhotosByIds_(params.spreadsheetId, params.ids));
    }
    const light = params.light === '1';
    return jsonOut_(getSnapshot(params.spreadsheetId, light));
  } catch (err) {
    return jsonOut_({ ok: false, backendVersion: BACKEND_VERSION, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.action === 'verifyTeacherPin') {
      const token = verifyTeacherPin(payload.pin);
      return jsonOut_({ ok: true, backendVersion: BACKEND_VERSION, token: token });
    }
    const res = saveSnapshot(payload);
    return jsonOut_(res);
  } catch (err) {
    return jsonOut_({ ok: false, backendVersion: BACKEND_VERSION, error: String(err && err.message ? err.message : err) });
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sha256Hex_(value) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value || ''));
  return digest.map(function(b) {
    const v = b < 0 ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

function verifyTeacherPin(pin) {
  const cleanPin = String(pin || '').trim();
  const isMatch = sha256Hex_(cleanPin) === EXPECTED_TEACHER_PIN_HASH;
  if (!isMatch) {
    throw new Error('รหัสผ่านคุณครูไม่ถูกต้อง');
  }
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('PTS_TEACHER_SESSION_' + token, '1', 21600);
  return token;
}

function isValidTeacher_(payload) {
  if (!payload) return false;
  const token = String(payload.teacherToken || '').trim();
  if (token && CacheService.getScriptCache().get('PTS_TEACHER_SESSION_' + token)) {
    return true;
  }
  if (payload.teacherPinHash && String(payload.teacherPinHash) === EXPECTED_TEACHER_PIN_HASH) {
    return true;
  }
  return false;
}

function savePhotoToDrive(recId, dataUrl) {
  // When teacher clicks "Run" on savePhotoToDrive in Apps Script editor, touch DriveApp so Google prompts for Drive OAuth permission
  if (!dataUrl) {
    DriveApp.getRootFolder().getName();
    return '';
  }
  const str = String(dataUrl).trim();
  if (str.indexOf('http') === 0) return str;
  if (str.indexOf('data:image') === 0) {
    let folder;
    const folders = DriveApp.getFoldersByName('PTSS_Plant_Photos');
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder('PTSS_Plant_Photos');
      try {
        folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {}
    }
    const commaIdx = str.indexOf(',');
    const base64Data = commaIdx >= 0 ? str.slice(commaIdx + 1) : str;
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', 'Plant_' + recId + '.jpg');
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200';
  }
  return '';
}

function savePhotoToPhotosSheet_(ss, recId, dataUrl) {
  let photoSheet = ss.getSheetByName('Photos');
  if (!photoSheet) {
    photoSheet = ss.insertSheet('Photos');
    photoSheet.getRange(1, 1, 1, 4).setValues([['ID', 'Chunks', 'Part1', 'Part2']]);
  } else if (photoSheet.getLastRow() === 0) {
    photoSheet.getRange(1, 1, 1, 4).setValues([['ID', 'Chunks', 'Part1', 'Part2']]);
  }
  const chunks = [];
  for (let i = 0; i < dataUrl.length; i += PHOTO_CHUNK_SIZE) {
    chunks.push(dataUrl.slice(i, i + PHOTO_CHUNK_SIZE));
  }
  const neededCols = 2 + chunks.length;
  const rows = photoSheet.getDataRange().getValues();
  let targetRowIdx = -1;
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][0] || '').trim() === recId) {
      targetRowIdx = r + 1;
      break;
    }
  }
  const rowArr = [recId, chunks.length].concat(chunks);
  if (targetRowIdx > 1) {
    const existingCols = Math.max(neededCols, rows[targetRowIdx - 1].length);
    while (rowArr.length < existingCols) rowArr.push('');
    photoSheet.getRange(targetRowIdx, 1, 1, rowArr.length).setValues([rowArr]);
  } else {
    photoSheet.getRange(Math.max(2, photoSheet.getLastRow() + 1), 1, 1, rowArr.length).setValues([rowArr]);
  }
  return 'sheet-photo:' + recId;
}

function savePhotoSmart_(ssId, recId, dataUrl, ssOptional) {
  if (!dataUrl) return { photoUrl: '', storage: 'none', photoError: '' };
  const str = String(dataUrl).trim();
  if (str.indexOf('http') === 0 || str.indexOf('sheet-photo:') === 0) {
    return { photoUrl: str, storage: 'existing', photoError: '' };
  }
  if (str.indexOf('data:image') !== 0) {
    return { photoUrl: '', storage: 'none', photoError: '' };
  }
  let driveErrMsg = '';
  try {
    const driveUrl = savePhotoToDrive(recId, str);
    if (driveUrl) {
      return { photoUrl: driveUrl, storage: 'drive', photoError: '' };
    }
  } catch (err) {
    driveErrMsg = String(err && err.message ? err.message : err);
  }
  // Fallback: store chunked image in separate Photos sheet tab so Records stays fast & clean
  try {
    const ss = ssOptional || SpreadsheetApp.openById(ssId);
    const refUrl = savePhotoToPhotosSheet_(ss, recId, str);
    return { photoUrl: refUrl, storage: 'photos_sheet', photoError: driveErrMsg };
  } catch (sheetErr) {
    return {
      photoUrl: '',
      storage: 'failed',
      photoError: driveErrMsg + ' | ' + String(sheetErr && sheetErr.message ? sheetErr.message : sheetErr)
    };
  }
}

function deletePhotoFromPhotosSheet_(ss, recId) {
  const photoSheet = ss.getSheetByName('Photos');
  if (!photoSheet || photoSheet.getLastRow() < 2) return;
  const rows = photoSheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0] || '').trim() === recId) {
      photoSheet.deleteRow(i + 1);
    }
  }
}

function getPhotos(idsParam) {
  return getPhotosByIds_(SPREADSHEET_ID, idsParam);
}

function getPhotosByIds_(spreadsheetId, idsParam) {
  const ssId = spreadsheetId || SPREADSHEET_ID;
  const ss = SpreadsheetApp.openById(ssId);
  const requested = {};
  const idList = String(idsParam || '').split(',').map(function(s) { return s.trim(); }).filter(Boolean);
  idList.forEach(function(id) { requested[id] = true; });

  const photos = {};
  const photoSheet = ss.getSheetByName('Photos');
  if (photoSheet && photoSheet.getLastRow() >= 2) {
    const pRows = photoSheet.getDataRange().getValues();
    for (let i = 1; i < pRows.length; i++) {
      const id = String(pRows[i][0] || '').trim();
      if (!id || (idList.length > 0 && !requested[id])) continue;
      const chunkCount = Number(pRows[i][1] || 0);
      let joined = '';
      const maxCol = chunkCount > 0 ? Math.min(pRows[i].length, 2 + chunkCount) : pRows[i].length;
      for (let c = 2; c < maxCol; c++) {
        joined += String(pRows[i][c] || '');
      }
      if (joined) photos[id] = joined;
    }
  }

  // Fallback check on Records sheet for unmigrated inline data:image
  const missingIds = idList.filter(function(id) { return !photos[id]; });
  if (missingIds.length > 0) {
    const missingMap = {};
    missingIds.forEach(function(id) { missingMap[id] = true; });
    const recSheet = getOrCreateRecordsSheet_(ss);
    const rRows = recSheet.getDataRange().getValues();
    for (let i = 1; i < rRows.length; i++) {
      const id = String(rRows[i][0] || '').trim();
      if (!id || !missingMap[id]) continue;
      const cell = String(rRows[i][12] || '').trim();
      if (cell.indexOf('data:image') === 0) {
        photos[id] = cell;
      }
    }
  }

  return { ok: true, backendVersion: BACKEND_VERSION, photos: photos };
}

function getOrCreateRecordsSheet_(ss) {
  const sheet = ss.getSheetByName('Records') || ss.insertSheet('Records');
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, RECORD_HEADERS.length).setValues([RECORD_HEADERS]);
  }
  return sheet;
}

function readGroupsSheet_(ss) {
  const groupSheet = ss.getSheetByName('Groups');
  const groups = [];
  const seen = {};
  if (groupSheet && groupSheet.getLastRow() >= 2) {
    const gRows = groupSheet.getDataRange().getValues();
    for (let j = 1; j < gRows.length; j++) {
      const val = String(gRows[j][0] || '').trim();
      if (val && !seen[val]) {
        seen[val] = true;
        groups.push(val);
      }
    }
  }
  const propInit = PropertiesService.getScriptProperties().getProperty('PTS_GROUPS_INITIALIZED') === 'true';
  const groupsInitialized = propInit || groups.length > 0;
  return { groups: groups, groupsInitialized: groupsInitialized };
}

function getGroupsOnly_(spreadsheetId) {
  const ss = SpreadsheetApp.openById(spreadsheetId || SPREADSHEET_ID);
  const gInfo = readGroupsSheet_(ss);
  return {
    ok: true,
    backendVersion: BACKEND_VERSION,
    spreadsheetId: spreadsheetId || SPREADSHEET_ID,
    groupsInitialized: gInfo.groupsInitialized,
    groups: gInfo.groups
  };
}

function getSnapshot(spreadsheetId, lightMode) {
  const ssId = spreadsheetId || SPREADSHEET_ID;
  const ss = SpreadsheetApp.openById(ssId);
  const sheet = getOrCreateRecordsSheet_(ss);
  const rows = sheet.getDataRange().getValues();
  const records = [];
  const photoRecordIds = [];
  const seenIds = {};
  let legacyInlinePhotosCount = 0;

  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    const id = String(rows[i][0]).trim();
    if (!id || seenIds[id]) continue;
    seenIds[id] = true;

    let photo = String(rows[i][12] || '').trim();
    const isLegacyInline = photo.indexOf('data:image') === 0 && photo.length > 2000;
    if (isLegacyInline) {
      legacyInlinePhotosCount++;
      if (lightMode && photo.length > 50000) {
        photo = '';
      }
    }
    if (photo) photoRecordIds.push(id);

    records.push({
      id: id,
      group: String(rows[i][1] || ''),
      zone: String(rows[i][2] || ''),
      name: String(rows[i][3] || ''),
      quantity: Number(rows[i][4] || 1),
      habit: String(rows[i][5] || ''),
      lat: Number(rows[i][6] || 0),
      lng: Number(rows[i][7] || 0),
      sunlight: String(rows[i][8] || ''),
      soil: String(rows[i][9] || ''),
      notes: String(rows[i][10] || ''),
      timestamp: String(rows[i][11] || ''),
      photo: photo
    });
  }

  const gInfo = readGroupsSheet_(ss);
  return {
    ok: true,
    backendVersion: BACKEND_VERSION,
    initialized: true,
    spreadsheetId: ssId,
    records: records,
    groups: gInfo.groups,
    groupsInitialized: gInfo.groupsInitialized,
    photoRecordIds: photoRecordIds,
    legacyInlinePhotosCount: legacyInlinePhotosCount
  };
}

function buildRecordRow_(recId, r, finalPhoto) {
  return [
    recId,
    String(r.group || ''),
    String(r.zone || ''),
    String(r.name || ''),
    Number(r.quantity || 1),
    String(r.habit || ''),
    Number(r.lat || 0),
    Number(r.lng || 0),
    String(r.sunlight || ''),
    String(r.soil || ''),
    String(r.notes || ''),
    String(r.timestamp || ''),
    String(finalPhoto || '')
  ];
}

function saveSnapshot(payload) {
  if (!payload) throw new Error('ไม่มีข้อมูลสำหรับบันทึก');
  const action = payload.action || 'saveSnapshot';
  const ssId = payload.spreadsheetId || SPREADSHEET_ID;

  if (action === 'saveGroups' || action === 'deleteRecord' || action === 'clearAllRecords' || payload.clearRecords || action === 'optimizeSheet') {
    if (!isValidTeacher_(payload)) {
      throw new Error('ต้องเข้าสู่ระบบคุณครูที่ถูกต้องก่อนดำเนินการนี้');
    }
  }

  // Try Google Drive upload BEFORE acquiring LockService so concurrent students never wait on Drive I/O
  let preDriveUrl = '';
  let preDriveError = '';
  let prePhotoDataUrl = '';
  let prePhotoRecId = '';

  if (action === 'upsertRecord' && payload.record && payload.photoDataUrl) {
    prePhotoRecId = String(payload.record.id || '').trim();
    prePhotoDataUrl = String(payload.photoDataUrl || '').trim();
  } else if (action === 'uploadPhoto' && payload.recordId && payload.dataUrl) {
    prePhotoRecId = String(payload.recordId || '').trim();
    prePhotoDataUrl = String(payload.dataUrl || '').trim();
  }

  if (prePhotoRecId && prePhotoDataUrl && prePhotoDataUrl.indexOf('data:image') === 0) {
    try {
      preDriveUrl = savePhotoToDrive(prePhotoRecId, prePhotoDataUrl);
    } catch (driveErr) {
      preDriveError = String(driveErr && driveErr.message ? driveErr.message : driveErr);
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(28000);
  try {
    const ss = SpreadsheetApp.openById(ssId);
    const sheet = getOrCreateRecordsSheet_(ss);

    // 1. Save teacher groups
    if (action === 'saveGroups') {
      const cleanGroups = [];
      const seenG = {};
      (Array.isArray(payload.groups) ? payload.groups : []).forEach(function(g) {
        const s = String(g || '').trim();
        if (s && !seenG[s]) {
          seenG[s] = true;
          cleanGroups.push(s);
        }
      });
      const groupSheet = ss.getSheetByName('Groups') || ss.insertSheet('Groups');
      groupSheet.clearContents();
      const gOut = [['ชื่อกลุ่มนักเรียน']].concat(cleanGroups.map(function(g) { return [g]; }));
      groupSheet.getRange(1, 1, gOut.length, 1).setValues(gOut);
      PropertiesService.getScriptProperties().setProperty('PTS_GROUPS_INITIALIZED', 'true');
      return { ok: true, backendVersion: BACKEND_VERSION, groups: cleanGroups };
    }

    // 2. Upsert single record (row-atomic, never calls clearContents)
    if (action === 'upsertRecord' && payload.record) {
      const r = payload.record;
      const recId = String(r.id || '').trim();
      if (!recId) throw new Error('ไม่มีรหัสรายการ');

      let finalPhoto = '';
      let photoStorage = 'none';
      if (preDriveUrl) {
        finalPhoto = preDriveUrl;
        photoStorage = 'drive';
      } else if (prePhotoDataUrl && prePhotoDataUrl.indexOf('data:image') === 0) {
        finalPhoto = savePhotoToPhotosSheet_(ss, recId, prePhotoDataUrl);
        photoStorage = 'photos_sheet';
      }

      const rows = sheet.getDataRange().getValues();
      let targetRowIdx = -1;
      let existingPhoto = '';
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === recId) {
          targetRowIdx = i + 1;
          existingPhoto = String(rows[i][12] || '').trim();
          break;
        }
      }
      if (!finalPhoto) {
        if (r.photo && (String(r.photo).indexOf('http') === 0 || String(r.photo).indexOf('sheet-photo:') === 0)) {
          finalPhoto = String(r.photo).trim();
        } else {
          finalPhoto = existingPhoto;
        }
      }

      const rowValues = buildRecordRow_(recId, r, finalPhoto);
      if (targetRowIdx > 1) {
        sheet.getRange(targetRowIdx, 1, 1, RECORD_HEADERS.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
      }
      return {
        ok: true,
        backendVersion: BACKEND_VERSION,
        id: recId,
        photoUrl: finalPhoto,
        photoStorage: photoStorage,
        photoError: preDriveError
      };
    }

    // 3. Upload photo for a single record
    if (action === 'uploadPhoto' && payload.recordId) {
      const recId = String(payload.recordId).trim();
      let finalUrl = preDriveUrl;
      let photoStorage = preDriveUrl ? 'drive' : 'none';
      if (!finalUrl && prePhotoDataUrl && prePhotoDataUrl.indexOf('data:image') === 0) {
        finalUrl = savePhotoToPhotosSheet_(ss, recId, prePhotoDataUrl);
        photoStorage = 'photos_sheet';
      }
      if (finalUrl) {
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][0] || '').trim() === recId) {
            sheet.getRange(i + 1, 13).setValue(finalUrl);
            break;
          }
        }
      }
      return { ok: true, backendVersion: BACKEND_VERSION, photoUrl: finalUrl, photoStorage: photoStorage, photoError: preDriveError };
    }

    // 4. Delete single record (teacher only)
    if (action === 'deleteRecord' && payload.recordId) {
      const recId = String(payload.recordId).trim();
      const rows = sheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0] || '').trim() === recId) {
          sheet.deleteRow(i + 1);
        }
      }
      deletePhotoFromPhotosSheet_(ss, recId);
      return { ok: true, backendVersion: BACKEND_VERSION };
    }

    // 5. Clear all records (teacher only)
    if (action === 'clearAllRecords' || payload.clearRecords) {
      sheet.clearContents();
      sheet.getRange(1, 1, 1, RECORD_HEADERS.length).setValues([RECORD_HEADERS]);
      const photoSheet = ss.getSheetByName('Photos');
      if (photoSheet) {
        photoSheet.clearContents();
        photoSheet.getRange(1, 1, 1, 4).setValues([['ID', 'Chunks', 'Part1', 'Part2']]);
      }
      return { ok: true, backendVersion: BACKEND_VERSION };
    }

    // 6. Optimize sheet: migrate legacy inline base64 photos to Google Drive OR separate Photos sheet (teacher only)
    if (action === 'optimizeSheet') {
      const rows = sheet.getDataRange().getValues();
      let migratedPhotos = 0;
      let driveCount = 0;
      let photosSheetCount = 0;
      const photoErrors = [];

      for (let i = 1; i < rows.length; i++) {
        const recId = String(rows[i][0] || '').trim();
        const photoCell = String(rows[i][12] || '').trim();
        if (recId && photoCell.indexOf('data:image') === 0) {
          const res = savePhotoSmart_(ssId, recId, photoCell, ss);
          if (res.photoUrl) {
            sheet.getRange(i + 1, 13).setValue(res.photoUrl);
            migratedPhotos++;
            if (res.storage === 'drive') driveCount++;
            else if (res.storage === 'photos_sheet') photosSheetCount++;
          }
          if (res.photoError) photoErrors.push(res.photoError);
        }
      }
      return {
        ok: true,
        backendVersion: BACKEND_VERSION,
        migratedPhotos: migratedPhotos,
        driveCount: driveCount,
        photosSheetCount: photosSheetCount,
        photoErrors: photoErrors.slice(0, 3),
        totalRecords: Math.max(0, rows.length - 1)
      };
    }

    // 7. Append-only mergeRecords (NEVER clears sheet, NEVER overwrites other students, NEVER touches Groups)
    const rows = sheet.getDataRange().getValues();
    const existingIds = {};
    for (let i = 1; i < rows.length; i++) {
      const id = String(rows[i][0] || '').trim();
      if (id) existingIds[id] = true;
    }
    const toAppend = [];
    (Array.isArray(payload.records) ? payload.records : []).forEach(function(r) {
      if (!r || !r.id) return;
      const id = String(r.id).trim();
      if (!id || id.indexOf('demo-') === 0 || existingIds[id]) return;
      existingIds[id] = true;
      const p = String(r.photo || '').trim();
      const photoUrl = (p.indexOf('http') === 0 || p.indexOf('sheet-photo:') === 0) ? p : '';
      toAppend.push(buildRecordRow_(id, r, photoUrl));
    });
    if (toAppend.length > 0) {
      const startRow = Math.max(2, sheet.getLastRow() + 1);
      sheet.getRange(startRow, 1, toAppend.length, RECORD_HEADERS.length).setValues(toAppend);
    }
    return { ok: true, backendVersion: BACKEND_VERSION, appended: toAppend.length, count: Object.keys(existingIds).length };
  } finally {
    lock.releaseLock();
  }
}
