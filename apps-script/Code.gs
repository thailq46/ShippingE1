/**
 * DeliveryV2 — Google Apps Script Backend for Template Management (Phase 2)
 * =========================================================================
 * Backend này chỉ lưu/đồng bộ cấu trúc mẫu biên bản (Template Schema) và tùy chọn
 * file Excel mẫu trống lên Google Sheets / Google Drive.
 * TUYỆT ĐỐI KHÔNG gửi dữ liệu chuyến xe, hóa đơn, PN, số lượng hay chữ ký.
 *
 * HƯỚNG DẪN DEPLOY TỪNG BƯỚC:
 * 1. Tạo một file Google Sheets mới (VD: "DeliveryV2 Templates DB").
 * 2. Vào menu: Extensions (Tiện ích mở rộng) → Apps Script.
 * 3. Xóa code mặc định trong Code.gs, dán toàn bộ nội dung file này vào và nhấn Lưu (Ctrl+S).
 * 4. (Khuyến nghị bảo mật & lưu file Excel gốc):
 *    Vào Project Settings (bánh răng) → Script Properties → Add script property:
 *    - API_KEY          : Khóa bí mật bất kỳ (nếu đặt, mọi request phải gửi kèm apiKey khớp).
 *    - DRIVE_FOLDER_ID  : ID thư mục Google Drive để lưu file Excel mẫu gốc (khi có rawFileBase64).
 * 5. Nhấn Deploy (Triển khai) → New deployment (Bản triển khai mới):
 *    - Select type: Web app
 *    - Execute as : Me (Tôi)
 *    - Who has access: Anyone (Bất kỳ ai) — cần thiết để fetch từ trình duyệt không qua OAuth popup.
 * 6. Nhấn Deploy, cấp quyền cho Google Sheets (& Drive nếu dùng DRIVE_FOLDER_ID).
 * 7. Copy đường dẫn Web App URL (dạng https://script.google.com/macros/s/.../exec)
 *    và dán vào Tab 3 "Đồng bộ Google Sheets & Sao lưu" trong DeliveryV2.
 * 8. Hai tab "Template_Families" và "Template_Versions" kèm header sẽ tự động được tạo ở request đầu tiên.
 *    Lưu ý: Sau mỗi lần sửa Code.gs, phải chọn Deploy → Manage deployments → Edit → New version để URL áp dụng bản mới.
 */

const SHEET_FAMILIES = 'Template_Families';
const SHEET_VERSIONS = 'Template_Versions';
const MAX_CELL_CHARS = 50000;

const FAMILY_HEADERS = [
  'family_id',
  'name',
  'match_keywords',
  'active_version_id',
  'latest_version',
  'updated_at',
];

const VERSION_HEADERS = [
  'version_id',
  'family_id',
  'version',
  'source_type',
  'change_note',
  'schema_json',
  'raw_file_url',
  'created_by',
  'created_at',
];

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function getScriptConfig() {
  const props = PropertiesService.getScriptProperties();
  return {
    apiKey: (props.getProperty('API_KEY') || '').trim(),
    driveFolderId: (props.getProperty('DRIVE_FOLDER_ID') || '').trim(),
  };
}

function isAuthorized(providedKey) {
  const {apiKey} = getScriptConfig();
  if (!apiKey) return true;
  return String(providedKey || '').trim() === apiKey;
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const familiesSheet = ensureSheet(ss, SHEET_FAMILIES, FAMILY_HEADERS);
  const versionsSheet = ensureSheet(ss, SHEET_VERSIONS, VERSION_HEADERS);
  return {ss, familiesSheet, versionsSheet};
}

function readRowsAsObjects(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map((row, idx) => {
    const obj = {_rowNumber: idx + 2};
    headers.forEach((h, c) => {
      obj[h] = row[c];
    });
    return obj;
  });
}

function toIsoOrString(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return value.toISOString();
  }
  return value == null ? '' : String(value);
}

function parseKeywords(raw) {
  if (Array.isArray(raw)) {
    return raw.map((k) => String(k || '').trim()).filter(Boolean);
  }
  return String(raw || '')
    .split(',')
    .map((k) => k.trim())
    .filter(Boolean);
}

function serializeFamily(row) {
  return {
    familyId: String(row.family_id || ''),
    name: String(row.name || ''),
    matchKeywords: parseKeywords(row.match_keywords),
    activeVersionId: String(row.active_version_id || ''),
    latestVersion: Number(row.latest_version) || 0,
    updatedAt: toIsoOrString(row.updated_at),
    syncStatus: 'synced',
  };
}

function serializeVersion(row) {
  let schema = {};
  try {
    schema = JSON.parse(String(row.schema_json || '{}'));
  } catch (err) {
    Logger.log(
      'Failed to parse schema_json for ' + row.version_id + ': ' + err,
    );
    schema = {};
  }
  return {
    versionId: String(row.version_id || ''),
    familyId: String(row.family_id || ''),
    version: Number(row.version) || 1,
    sourceType: String(row.source_type || 'manual_edit'),
    changeNote: String(row.change_note || ''),
    schema: schema,
    rawFileUrl: String(row.raw_file_url || ''),
    createdBy: String(row.created_by || 'Admin'),
    createdAt: toIsoOrString(row.created_at),
    syncStatus: 'synced',
  };
}

function stringifySchemaChecked(schema) {
  const json = JSON.stringify(schema || {});
  if (json.length > MAX_CELL_CHARS) {
    throw new Error(
      'SCHEMA_TOO_LARGE: Kích thước schema (' +
        json.length +
        ' ký tự) vượt quá giới hạn ' +
        MAX_CELL_CHARS +
        ' ký tự/ô của Google Sheets.',
    );
  }
  return json;
}

function saveRawFileToDrive(base64Data, fileName, mimeType) {
  const {driveFolderId} = getScriptConfig();
  if (!driveFolderId || !base64Data || !fileName) {
    return {url: '', error: ''};
  }
  try {
    const folder = DriveApp.getFolderById(driveFolderId);
    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(
      bytes,
      mimeType ||
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      fileName,
    );
    const file = folder.createFile(blob);
    return {url: file.getUrl(), error: ''};
  } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    Logger.log('saveRawFileToDrive error: ' + msg);
    return {url: '', error: msg};
  }
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!isAuthorized(params.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    const action = String(params.action || 'ping');
    const {ss, familiesSheet, versionsSheet} = ensureDatabase();

    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          serverTime: new Date().toISOString(),
          familiesCount: Math.max(0, familiesSheet.getLastRow() - 1),
          versionsCount: Math.max(0, versionsSheet.getLastRow() - 1),
        },
      });
    }

    if (action === 'getMeta') {
      const families = readRowsAsObjects(familiesSheet, FAMILY_HEADERS).map(
        serializeFamily,
      );
      return jsonResponse({
        ok: true,
        data: {
          serverTime: new Date().toISOString(),
          families: families,
        },
      });
    }

    if (action === 'listAll') {
      const families = readRowsAsObjects(familiesSheet, FAMILY_HEADERS).map(
        serializeFamily,
      );
      const versions = readRowsAsObjects(versionsSheet, VERSION_HEADERS).map(
        serializeVersion,
      );
      return jsonResponse({
        ok: true,
        data: {
          serverTime: new Date().toISOString(),
          families: families,
          versions: versions,
        },
      });
    }

    return jsonResponse({ok: false, error: 'UNKNOWN_GET_ACTION'});
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err),
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    const rawBody =
      e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);

    if (!isAuthorized(body.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    lock.waitLock(10000);
    lockAcquired = true;

    const action = String(body.action || '');
    const {familiesSheet, versionsSheet} = ensureDatabase();
    const nowIso = new Date().toISOString();

    if (action === 'seedDefaults') {
      const existingFamilies = readRowsAsObjects(familiesSheet, FAMILY_HEADERS);
      if (existingFamilies.length > 0) {
        return jsonResponse({
          ok: true,
          data: {
            seeded: false,
            message: 'Remote đã có dữ liệu, bỏ qua seedDefaults.',
          },
        });
      }

      const families = Array.isArray(body.families) ? body.families : [];
      const versions = Array.isArray(body.versions) ? body.versions : [];

      const familyRows = families.map((f) => [
        String(f.familyId || ''),
        String(f.name || f.familyId || ''),
        parseKeywords(f.matchKeywords).join(', '),
        String(f.activeVersionId || ''),
        Number(f.latestVersion) || 1,
        toIsoOrString(f.updatedAt) || nowIso,
      ]);

      const versionRows = versions.map((v) => [
        String(v.versionId || ''),
        String(v.familyId || ''),
        Number(v.version) || 1,
        String(v.sourceType || 'default'),
        String(v.changeNote || ''),
        stringifySchemaChecked(v.schema),
        String(v.rawFileUrl || ''),
        String(v.createdBy || 'System'),
        toIsoOrString(v.createdAt) || nowIso,
      ]);

      if (familyRows.length > 0) {
        familiesSheet
          .getRange(2, 1, familyRows.length, FAMILY_HEADERS.length)
          .setValues(familyRows);
      }
      if (versionRows.length > 0) {
        versionsSheet
          .getRange(2, 1, versionRows.length, VERSION_HEADERS.length)
          .setValues(versionRows);
      }

      return jsonResponse({
        ok: true,
        data: {
          seeded: true,
          familiesCount: familyRows.length,
          versionsCount: versionRows.length,
        },
      });
    }

    if (action === 'createVersion') {
      const familyId = String(body.familyId || '').trim();
      const familyName = String(body.name || familyId).trim();
      const schema = body.schema || {};
      const schemaJson = stringifySchemaChecked(schema);
      const sourceType = String(body.sourceType || 'manual_edit');
      const changeNote = String(body.changeNote || '');
      const createdBy = String(body.createdBy || 'Admin');
      const setActive = body.setActive !== false;

      if (!familyId) {
        return jsonResponse({ok: false, error: 'MISSING_FAMILY_ID'});
      }

      const families = readRowsAsObjects(familiesSheet, FAMILY_HEADERS);
      const existingFamily = families.find(
        (f) => String(f.family_id) === familyId,
      );

      const matchKeywords =
        body.matchKeywords !== undefined
          ? parseKeywords(body.matchKeywords).join(', ')
          : existingFamily
            ? String(existingFamily.match_keywords || '')
            : '';

      // Server computes next version atomically to avoid version collision
      const versions = readRowsAsObjects(versionsSheet, VERSION_HEADERS);
      const maxVerInSheet = versions
        .filter((v) => String(v.family_id) === familyId)
        .reduce((max, v) => Math.max(max, Number(v.version) || 0), 0);
      const latestFromFamily = existingFamily
        ? Number(existingFamily.latest_version) || 0
        : 0;
      const nextVersion = Math.max(maxVerInSheet, latestFromFamily) + 1;
      const versionId = familyId + '_v' + nextVersion;

      const driveResult = saveRawFileToDrive(
        body.rawFileBase64,
        body.rawFileName,
        body.rawFileMimeType,
      );

      versionsSheet.appendRow([
        versionId,
        familyId,
        nextVersion,
        sourceType,
        changeNote,
        schemaJson,
        driveResult.url,
        createdBy,
        nowIso,
      ]);

      const activeVersionId =
        setActive || !existingFamily
          ? versionId
          : String(existingFamily.active_version_id || versionId);

      if (existingFamily) {
        familiesSheet
          .getRange(existingFamily._rowNumber, 1, 1, FAMILY_HEADERS.length)
          .setValues([
            [
              familyId,
              familyName,
              matchKeywords,
              activeVersionId,
              nextVersion,
              nowIso,
            ],
          ]);
      } else {
        familiesSheet.appendRow([
          familyId,
          familyName,
          matchKeywords,
          activeVersionId,
          nextVersion,
          nowIso,
        ]);
      }

      const payload = {
        family: {
          familyId: familyId,
          name: familyName,
          matchKeywords: parseKeywords(matchKeywords),
          activeVersionId: activeVersionId,
          latestVersion: nextVersion,
          updatedAt: nowIso,
          syncStatus: 'synced',
        },
        version: {
          versionId: versionId,
          familyId: familyId,
          version: nextVersion,
          sourceType: sourceType,
          changeNote: changeNote,
          schema: schema,
          rawFileUrl: driveResult.url,
          createdBy: createdBy,
          createdAt: nowIso,
          syncStatus: 'synced',
        },
      };
      if (driveResult.error) {
        payload.rawFileError = driveResult.error;
      }

      return jsonResponse({ok: true, data: payload});
    }

    if (action === 'setActiveVersion') {
      const familyId = String(body.familyId || '').trim();
      const activeVersionId = String(body.activeVersionId || '').trim();
      if (!familyId || !activeVersionId) {
        return jsonResponse({ok: false, error: 'MISSING_FIELDS'});
      }

      const families = readRowsAsObjects(familiesSheet, FAMILY_HEADERS);
      const existingFamily = families.find(
        (f) => String(f.family_id) === familyId,
      );
      if (!existingFamily) {
        return jsonResponse({ok: false, error: 'FAMILY_NOT_FOUND'});
      }

      const versions = readRowsAsObjects(versionsSheet, VERSION_HEADERS);
      const matchingVersion = versions.find(
        (v) =>
          String(v.family_id) === familyId &&
          String(v.version_id) === activeVersionId,
      );
      if (!matchingVersion) {
        return jsonResponse({ok: false, error: 'VERSION_NOT_FOUND'});
      }

      familiesSheet
        .getRange(existingFamily._rowNumber, 4)
        .setValue(activeVersionId);
      familiesSheet.getRange(existingFamily._rowNumber, 6).setValue(nowIso);

      return jsonResponse({
        ok: true,
        data: {
          familyId: familyId,
          activeVersionId: activeVersionId,
          updatedAt: nowIso,
        },
      });
    }

    if (action === 'deleteFamily') {
      const familyId = String(body.familyId || '').trim();
      if (!familyId) {
        return jsonResponse({ok: false, error: 'MISSING_FAMILY_ID'});
      }

      const versions = readRowsAsObjects(versionsSheet, VERSION_HEADERS);
      const versionRowsToDelete = versions
        .filter((v) => String(v.family_id) === familyId)
        .map((v) => v._rowNumber)
        .sort((a, b) => b - a);
      versionRowsToDelete.forEach((rowNum) => {
        versionsSheet.deleteRow(rowNum);
      });

      const families = readRowsAsObjects(familiesSheet, FAMILY_HEADERS);
      const familyRowsToDelete = families
        .filter((f) => String(f.family_id) === familyId)
        .map((f) => f._rowNumber)
        .sort((a, b) => b - a);
      if (familyRowsToDelete.length === 0 && versionRowsToDelete.length === 0) {
        return jsonResponse({ok: false, error: 'FAMILY_NOT_FOUND'});
      }
      familyRowsToDelete.forEach((rowNum) => {
        familiesSheet.deleteRow(rowNum);
      });

      return jsonResponse({
        ok: true,
        data: {
          familyId: familyId,
          deletedFamilies: familyRowsToDelete.length,
          deletedVersions: versionRowsToDelete.length,
          updatedAt: nowIso,
        },
      });
    }

    return jsonResponse({ok: false, error: 'UNKNOWN_POST_ACTION'});
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err),
    });
  } finally {
    if (lockAcquired) {
      try {
        SpreadsheetApp.flush();
      } catch (flushErr) {
        Logger.log('flush error: ' + flushErr);
      }
      lock.releaseLock();
    }
  }
}
