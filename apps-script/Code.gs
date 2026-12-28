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
 * 4. (Tùy chọn bảo mật & lưu file Excel gốc):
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
 */

const SHEET_FAMILIES = 'Template_Families';
const SHEET_VERSIONS = 'Template_Versions';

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
    updatedAt: String(row.updated_at || ''),
    syncStatus: 'synced',
  };
}

function serializeVersion(row) {
  let schema = {};
  try {
    schema = JSON.parse(String(row.schema_json || '{}'));
  } catch (err) {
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
    createdAt: String(row.created_at || ''),
    syncStatus: 'synced',
  };
}

function saveRawFileToDrive(base64Data, fileName, mimeType) {
  const {driveFolderId} = getScriptConfig();
  if (!driveFolderId || !base64Data || !fileName) return '';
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
    return file.getUrl();
  } catch (err) {
    return '';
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
    return jsonResponse({ok: false, error: String(err && err.message ? err.message : err)});
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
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

      families.forEach((f) => {
        familiesSheet.appendRow([
          f.familyId,
          f.name,
          parseKeywords(f.matchKeywords).join(', '),
          f.activeVersionId,
          Number(f.latestVersion) || 1,
          f.updatedAt || nowIso,
        ]);
      });

      versions.forEach((v) => {
        versionsSheet.appendRow([
          v.versionId,
          v.familyId,
          Number(v.version) || 1,
          v.sourceType || 'default',
          v.changeNote || '',
          JSON.stringify(v.schema || {}),
          v.rawFileUrl || '',
          v.createdBy || 'System',
          v.createdAt || nowIso,
        ]);
      });

      return jsonResponse({
        ok: true,
        data: {
          seeded: true,
          familiesCount: families.length,
          versionsCount: versions.length,
        },
      });
    }

    if (action === 'createVersion') {
      const familyId = String(body.familyId || '').trim();
      const familyName = String(body.name || familyId).trim();
      const matchKeywords = parseKeywords(body.matchKeywords).join(', ');
      const schema = body.schema || {};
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

      const rawFileUrl = saveRawFileToDrive(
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
        JSON.stringify(schema),
        rawFileUrl,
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

      return jsonResponse({
        ok: true,
        data: {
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
            rawFileUrl: rawFileUrl,
            createdBy: createdBy,
            createdAt: nowIso,
            syncStatus: 'synced',
          },
        },
      });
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

    return jsonResponse({ok: false, error: 'UNKNOWN_POST_ACTION'});
  } catch (err) {
    return jsonResponse({ok: false, error: String(err && err.message ? err.message : err)});
  } finally {
    if (lockAcquired) {
      lock.releaseLock();
    }
  }
}
