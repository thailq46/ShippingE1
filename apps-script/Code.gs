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
const SHEET_USERS = 'Users';
const SHEET_APP_CONFIG = '_AppConfig';
const GLOBAL_APP_CONFIG_KEY = 'deliveryHubGlobalConfig';
const MAX_CELL_CHARS = 50000;
const JWT_TTL_SECONDS = 600; // Hết hạn sau 10 phút

const APP_CONFIG_HEADERS = ['config_key', 'config_value_json', 'updated_at'];

const DEFAULT_GLOBAL_APP_CONFIG = {
  shipmentColumnConfig: {
    date: 'Pick up date, Ship Date',
    dn: 'DN',
    gpn: 'GPN',
    quantity: 'SHIPPING QTY',
  },
  orderPacking: {
    a1SheetName: 'A1',
    planSheetName: 'Plan ship',
  },
};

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
  'created_by_email',
  'created_at',
];

const USER_HEADERS = [
  'user_id',
  'username',
  'password_hash',
  'display_name',
  'role',
  'status',
  'created_at',
  'updated_at',
  'last_login_at',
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
    return sheet;
  }
  // Safe additive migration: append any missing columns at the end without shifting existing rows
  const lastCol = Math.max(sheet.getLastColumn(), headers.length);
  const currentRow1 = sheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(function (h) {
      return String(h || '').trim();
    });
  while (currentRow1.length > 0 && !currentRow1[currentRow1.length - 1]) {
    currentRow1.pop();
  }
  const existingSet = {};
  currentRow1.forEach(function (h) {
    if (h) existingSet[h] = true;
  });
  headers.forEach(function (h) {
    if (!existingSet[h]) {
      currentRow1.push(h);
      sheet.getRange(1, currentRow1.length).setValue(h);
    }
  });
  return sheet;
}

function getSheetHeaders(sheet, fallbackHeaders) {
  const lastCol = sheet.getLastColumn();
  if (lastCol <= 0) return fallbackHeaders.slice();
  const row1 = sheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(function (h) {
      return String(h || '').trim();
    });
  while (row1.length > 0 && !row1[row1.length - 1]) {
    row1.pop();
  }
  return row1.length > 0 ? row1 : fallbackHeaders.slice();
}

function appendObjectRow(sheet, fallbackHeaders, obj) {
  const headers = getSheetHeaders(sheet, fallbackHeaders);
  const row = headers.map(function (h) {
    return obj[h] !== undefined ? obj[h] : '';
  });
  sheet.appendRow(row);
}

function getCallerGoogleEmail(fallbackEmail) {
  try {
    const email = String(Session.getActiveUser().getEmail() || '').trim();
    if (email) return email;
  } catch (err) {
    // Expected when deployed as "Execute as: Me" with "Who has access: Anyone"
  }
  return String(fallbackEmail || '').trim();
}

function ensureDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const familiesSheet = ensureSheet(ss, SHEET_FAMILIES, FAMILY_HEADERS);
  const versionsSheet = ensureSheet(ss, SHEET_VERSIONS, VERSION_HEADERS);
  const usersSheet = ensureSheet(ss, SHEET_USERS, USER_HEADERS);
  const appConfigSheet = ensureSheet(ss, SHEET_APP_CONFIG, APP_CONFIG_HEADERS);
  return {ss, familiesSheet, versionsSheet, usersSheet, appConfigSheet};
}

function isAdminRole(role) {
  const r = String(role || '').toLowerCase();
  return r === 'admin' || r === 'super_admin';
}

function isSuperAdminRole(role) {
  return String(role || '').toLowerCase() === 'super_admin';
}

function normalizeGlobalAppConfig(raw) {
  const src = raw && typeof raw === 'object' ? raw : {};
  const ship =
    src.shipmentColumnConfig && typeof src.shipmentColumnConfig === 'object'
      ? src.shipmentColumnConfig
      : {};
  const op =
    src.orderPacking && typeof src.orderPacking === 'object'
      ? src.orderPacking
      : {};
  const dShip = DEFAULT_GLOBAL_APP_CONFIG.shipmentColumnConfig;
  const dOp = DEFAULT_GLOBAL_APP_CONFIG.orderPacking;
  return {
    shipmentColumnConfig: {
      date: String(ship.date || dShip.date).trim() || dShip.date,
      dn: String(ship.dn || dShip.dn).trim() || dShip.dn,
      gpn: String(ship.gpn || dShip.gpn).trim() || dShip.gpn,
      quantity:
        String(ship.quantity || dShip.quantity).trim() || dShip.quantity,
    },
    orderPacking: {
      a1SheetName:
        String(op.a1SheetName || dOp.a1SheetName).trim() || dOp.a1SheetName,
      planSheetName:
        String(op.planSheetName || dOp.planSheetName).trim() ||
        dOp.planSheetName,
    },
  };
}

function readGlobalAppConfig(appConfigSheet) {
  if (!appConfigSheet || appConfigSheet.getLastRow() < 2) {
    return {
      config: normalizeGlobalAppConfig(null),
      updatedAt: '',
    };
  }
  const rows = appConfigSheet
    .getRange(2, 1, appConfigSheet.getLastRow() - 1, 3)
    .getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === GLOBAL_APP_CONFIG_KEY) {
      let parsed = null;
      try {
        parsed = JSON.parse(String(rows[i][1] || '{}'));
      } catch (err) {
        parsed = null;
      }
      return {
        config: normalizeGlobalAppConfig(parsed),
        updatedAt: toIsoOrString(rows[i][2]),
      };
    }
  }
  return {
    config: normalizeGlobalAppConfig(null),
    updatedAt: '',
  };
}

function writeGlobalAppConfig(appConfigSheet, nextConfig, nowIso) {
  const normalized = normalizeGlobalAppConfig(nextConfig);
  const jsonText = JSON.stringify(normalized);
  if (jsonText.length > MAX_CELL_CHARS) {
    throw new Error('CONFIG_TOO_LARGE');
  }
  let targetRow = -1;
  if (appConfigSheet.getLastRow() >= 2) {
    const keys = appConfigSheet
      .getRange(2, 1, appConfigSheet.getLastRow() - 1, 1)
      .getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === GLOBAL_APP_CONFIG_KEY) {
        targetRow = i + 2;
        break;
      }
    }
  }
  if (targetRow > 0) {
    appConfigSheet
      .getRange(targetRow, 1, 1, 3)
      .setValues([[GLOBAL_APP_CONFIG_KEY, jsonText, nowIso]]);
  } else {
    appConfigSheet.appendRow([GLOBAL_APP_CONFIG_KEY, jsonText, nowIso]);
  }
  return {config: normalized, updatedAt: nowIso};
}

// ======================= JWT HS256 & USER AUTH =======================
function getOrCreateJwtSecret() {
  const props = PropertiesService.getScriptProperties();
  let secret = (props.getProperty('JWT_SECRET') || '').trim();
  if (!secret) {
    // Tự sinh secret ngẫu nhiên lần đầu (nếu dùng OrderPacking.gs ở project riêng,
    // hãy copy giá trị JWT_SECRET này từ Script Properties sang OrderPacking.gs).
    secret =
      Utilities.getUuid().replace(/-/g, '') +
      Utilities.getUuid().replace(/-/g, '');
    props.setProperty('JWT_SECRET', secret);
  }
  return secret;
}

function bytesToHex(bytes) {
  return bytes
    .map(function (b) {
      const v = b < 0 ? b + 256 : b;
      return ('0' + v.toString(16)).slice(-2);
    })
    .join('');
}

function base64UrlEncodeBytes(bytes) {
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

function base64UrlEncodeString(str) {
  const bytes = Utilities.newBlob(String(str), 'application/json').getBytes();
  return base64UrlEncodeBytes(bytes);
}

function base64UrlDecodeString(b64url) {
  let s = String(b64url || '')
    .replace(/-/g, '+')
    .replace(/_/g, '/');
  while (s.length % 4 !== 0) s += '=';
  return Utilities.newBlob(Utilities.base64Decode(s)).getDataAsString('UTF-8');
}

function constantTimeEqual(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

function sha256Hex(text) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(text),
    Utilities.Charset.UTF_8,
  );
  return bytesToHex(digest);
}

function hashPassword(password, salt) {
  const s = salt || Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const hash = sha256Hex(s + ':' + String(password));
  return s + ':' + hash;
}

function verifyPassword(password, storedHash) {
  const raw = String(storedHash || '');
  const parts = raw.split(':');
  if (parts.length !== 2 || !parts[0] || !parts[1]) return false;
  const computed = sha256Hex(parts[0] + ':' + String(password));
  return constantTimeEqual(computed, parts[1]);
}

function signJwt(payload, secret) {
  const headerB64 = base64UrlEncodeString(
    JSON.stringify({alg: 'HS256', typ: 'JWT'}),
  );
  const payloadB64 = base64UrlEncodeString(JSON.stringify(payload));
  const signingInput = headerB64 + '.' + payloadB64;
  const sigBytes = Utilities.computeHmacSha256Signature(signingInput, secret);
  return signingInput + '.' + base64UrlEncodeBytes(sigBytes);
}

function verifyJwt(token, secret) {
  const raw = String(token || '').trim();
  if (!raw) return {ok: false, error: 'AUTH_REQUIRED'};
  const parts = raw.split('.');
  if (parts.length !== 3) return {ok: false, error: 'TOKEN_INVALID'};

  try {
    const header = JSON.parse(base64UrlDecodeString(parts[0]));
    if (!header || header.alg !== 'HS256') {
      return {ok: false, error: 'TOKEN_INVALID'};
    }
    const signingInput = parts[0] + '.' + parts[1];
    const expectedSig = base64UrlEncodeBytes(
      Utilities.computeHmacSha256Signature(signingInput, secret),
    );
    if (!constantTimeEqual(expectedSig, parts[2])) {
      return {ok: false, error: 'TOKEN_INVALID'};
    }

    const payload = JSON.parse(base64UrlDecodeString(parts[1]));
    const nowSec = Math.floor(Date.now() / 1000);
    if (!payload || !payload.exp || nowSec >= Number(payload.exp)) {
      return {ok: false, error: 'TOKEN_EXPIRED'};
    }
    return {ok: true, payload: payload};
  } catch (err) {
    return {ok: false, error: 'TOKEN_INVALID'};
  }
}

function serializeUserPublic(row) {
  return {
    userId: String(row.user_id || ''),
    username: String(row.username || ''),
    displayName: String(row.display_name || row.username || ''),
    role: String(row.role || 'user').toLowerCase(),
    status: String(row.status || 'active').toLowerCase(),
    createdAt: toIsoOrString(row.created_at),
    updatedAt: toIsoOrString(row.updated_at),
    lastLoginAt: toIsoOrString(row.last_login_at),
  };
}

function findUserByUsername(usersSheet, username) {
  const target = String(username || '')
    .trim()
    .toLowerCase();
  if (!target) return null;
  const rows = readRowsAsObjects(usersSheet, USER_HEADERS);
  return (
    rows.find(function (u) {
      return (
        String(u.username || '')
          .trim()
          .toLowerCase() === target
      );
    }) || null
  );
}

const LOGIN_MAX_FAILS = 5;
const LOGIN_LOCK_MS = 10 * 60 * 1000;

function getPasswordVersion(username) {
  const clean = String(username || '').trim().toLowerCase();
  if (!clean) return 0;
  try {
    const val = PropertiesService.getScriptProperties().getProperty('PWD_VER_' + clean);
    return Number(val || 0) || 0;
  } catch (err) {
    return 0;
  }
}

function bumpPasswordVersion(username) {
  const clean = String(username || '').trim().toLowerCase();
  if (!clean) return 0;
  const next = getPasswordVersion(clean) + 1;
  PropertiesService.getScriptProperties().setProperty('PWD_VER_' + clean, String(next));
  return next;
}

function readLoginFailState(username) {
  const clean = String(username || '').trim().toLowerCase();
  if (!clean) return {count: 0, lockedUntil: 0};
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('LOGIN_FAIL_' + clean);
    if (!raw) return {count: 0, lockedUntil: 0};
    const parsed = JSON.parse(raw);
    return {
      count: Number(parsed && parsed.count) || 0,
      lockedUntil: Number(parsed && parsed.lockedUntil) || 0,
    };
  } catch (err) {
    return {count: 0, lockedUntil: 0};
  }
}

function recordLoginFailure(username) {
  const clean = String(username || '').trim().toLowerCase();
  if (!clean) return {count: 0, lockedUntil: 0, locked: false};
  const now = Date.now();
  const prev = readLoginFailState(clean);
  const count = prev.lockedUntil && now >= prev.lockedUntil ? 1 : prev.count + 1;
  const locked = count >= LOGIN_MAX_FAILS;
  const lockedUntil = locked ? now + LOGIN_LOCK_MS : 0;
  try {
    PropertiesService.getScriptProperties().setProperty(
      'LOGIN_FAIL_' + clean,
      JSON.stringify({count: count, lockedUntil: lockedUntil}),
    );
  } catch (err) {
    // ignore property write error
  }
  return {count: count, lockedUntil: lockedUntil, locked: locked};
}

function clearLoginFailures(username) {
  const clean = String(username || '').trim().toLowerCase();
  if (!clean) return;
  try {
    const props = PropertiesService.getScriptProperties();
    if (typeof props.deleteProperty === 'function') {
      props.deleteProperty('LOGIN_FAIL_' + clean);
    } else {
      props.setProperty('LOGIN_FAIL_' + clean, JSON.stringify({count: 0, lockedUntil: 0}));
    }
  } catch (err) {
    // ignore
  }
}

/**
 * Chạy 1 lần trực tiếp trong trình soạn thảo Apps Script để tạo tab Users + tài khoản admin đầu tiên.
 * Mật khẩu khởi tạo được đọc từ Script Properties `INIT_ADMIN_PASSWORD`, hoặc tự sinh ngẫu nhiên 1 lần.
 */
function setupInitialAdmin() {
  const {usersSheet} = ensureDatabase();
  const secret = getOrCreateJwtSecret();
  const defaultUsername = 'v1584553';
  const existing = findUserByUsername(usersSheet, defaultUsername);
  if (existing) {
    Logger.log(
      'Tài khoản admin ' +
        defaultUsername.toUpperCase() +
        ' đã tồn tại. JWT_SECRET dài: ' +
        secret.length +
        ' ký tự.',
    );
    return;
  }
  const initPassword =
    (
      PropertiesService.getScriptProperties().getProperty('INIT_ADMIN_PASSWORD') ||
      ''
    ).trim() || Utilities.getUuid().replace(/-/g, '').slice(0, 12) + '@A1';
  const nowIso = new Date().toISOString();
  usersSheet.appendRow([
    'usr_' + Utilities.getUuid().slice(0, 8),
    defaultUsername,
    hashPassword(initPassword),
    'V1584553',
    'admin',
    'active',
    nowIso,
    nowIso,
    '',
  ]);
  Logger.log(
    'Đã tạo tài khoản admin V1584553. Vui lòng đổi mật khẩu ngay sau lần đăng nhập đầu tiên!',
  );
  Logger.log(
    'Copy JWT_SECRET trong Project Settings -> Script Properties sang OrderPacking.gs nếu dùng 2 project Apps Script khác nhau.',
  );
}

/**
 * Chạy 1 lần trong Apps Script để tạo/cập nhật tài khoản chủ hệ thống (super_admin).
 * Mật khẩu khởi tạo được đọc từ Script Properties `INIT_SUPER_ADMIN_PASSWORD`, hoặc tự sinh ngẫu nhiên 1 lần.
 */
function setupSuperAdmin() {
  const {usersSheet} = ensureDatabase();
  getOrCreateJwtSecret();
  const targetUsername = 'v1584553_sp';
  const existing = findUserByUsername(usersSheet, targetUsername);
  const nowIso = new Date().toISOString();
  if (existing) {
    usersSheet.getRange(existing._rowNumber, 5).setValue('super_admin');
    usersSheet.getRange(existing._rowNumber, 6).setValue('active');
    usersSheet.getRange(existing._rowNumber, 8).setValue(nowIso);
    Logger.log(
      'Tài khoản super_admin ' +
        targetUsername.toUpperCase() +
        ' đã tồn tại — đã đảm bảo quyền super_admin và trạng thái active.',
    );
    return;
  }
  const initPassword =
    (
      PropertiesService.getScriptProperties().getProperty(
        'INIT_SUPER_ADMIN_PASSWORD',
      ) || ''
    ).trim() || Utilities.getUuid().replace(/-/g, '').slice(0, 12) + '@S1';
  usersSheet.appendRow([
    'usr_' + Utilities.getUuid().slice(0, 8),
    targetUsername,
    hashPassword(initPassword),
    'V1584553_SP',
    'super_admin',
    'active',
    nowIso,
    nowIso,
    '',
  ]);
  Logger.log(
    'Đã tạo tài khoản super_admin V1584553_SP. Vui lòng đổi mật khẩu ngay sau lần đăng nhập đầu tiên!',
  );
}

function issueTokenForUser(userRow) {
  const secret = getOrCreateJwtSecret();
  const nowSec = Math.floor(Date.now() / 1000);
  const expSec = nowSec + JWT_TTL_SECONDS;
  const pub = serializeUserPublic(userRow);
  const payload = {
    sub: pub.userId,
    username: pub.username,
    displayName: pub.displayName,
    role: pub.role,
    pv: getPasswordVersion(pub.username),
    iat: nowSec,
    exp: expSec,
  };
  return {
    token: signJwt(payload, secret),
    user: pub,
    issuedAt: new Date(nowSec * 1000).toISOString(),
    expiresAt: new Date(expSec * 1000).toISOString(),
    expiresInSec: JWT_TTL_SECONDS,
  };
}

function authenticateRequestToken(usersSheet, token, requiredRole) {
  const secret = getOrCreateJwtSecret();
  const verified = verifyJwt(token, secret);
  if (!verified.ok) return verified;

  const user = findUserByUsername(usersSheet, verified.payload.username);
  if (!user || String(user.status || '').toLowerCase() !== 'active') {
    return {ok: false, error: 'USER_DISABLED_OR_NOT_FOUND'};
  }
  const pub = serializeUserPublic(user);
  if (Number(verified.payload.pv || 0) < getPasswordVersion(pub.username)) {
    return {ok: false, error: 'TOKEN_INVALID'};
  }
  if (requiredRole === 'super_admin') {
    if (!isSuperAdminRole(pub.role)) {
      return {ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'};
    }
  } else if (requiredRole === true || requiredRole === 'admin') {
    if (!isAdminRole(pub.role)) {
      return {ok: false, error: 'FORBIDDEN_ADMIN_ONLY'};
    }
  }
  return {ok: true, payload: verified.payload, user: pub};
}

function readRowsAsObjects(sheet, fallbackHeaders) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const headers = getSheetHeaders(sheet, fallbackHeaders);
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map((row, idx) => {
    const obj = {_rowNumber: idx + 2};
    headers.forEach((h, c) => {
      if (h) obj[h] = row[c];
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
    createdByEmail: String(row.created_by_email || ''),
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
  return handleDoGet_(e);
}

function handleDoGet_(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!isAuthorized(params.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    const action = String(params.action || 'ping');
    const {ss, familiesSheet, versionsSheet, usersSheet, appConfigSheet} =
      ensureDatabase();

    if (action === 'getAppConfig') {
      const cfg = readGlobalAppConfig(appConfigSheet);
      return jsonResponse({
        ok: true,
        data: {
          shipmentColumnConfig: cfg.config.shipmentColumnConfig,
          orderPacking: cfg.config.orderPacking,
          updatedAt: cfg.updatedAt,
        },
      });
    }

    if (action === 'verifyToken') {
      const auth = authenticateRequestToken(usersSheet, params.token, false);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const expMs = Number(auth.payload.exp) * 1000;
      return jsonResponse({
        ok: true,
        data: {
          user: auth.user,
          expiresAt: new Date(expMs).toISOString(),
          expiresInSec: Math.max(0, Math.floor((expMs - Date.now()) / 1000)),
        },
      });
    }

    if (action === 'listUsers') {
      const auth = authenticateRequestToken(usersSheet, params.token, true);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const users = readRowsAsObjects(usersSheet, USER_HEADERS).map(
        serializeUserPublic,
      );
      return jsonResponse({ok: true, data: {users: users}});
    }

    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          serverTime: new Date().toISOString(),
          callerEmail: getCallerGoogleEmail(''),
          familiesCount: Math.max(0, familiesSheet.getLastRow() - 1),
          versionsCount: Math.max(0, versionsSheet.getLastRow() - 1),
          usersCount: Math.max(0, usersSheet.getLastRow() - 1),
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
  return handleDoPost_(e);
}

function handleDoPost_(e) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    const rawBody =
      e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);

    if (!isAuthorized(body.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    const preAction = String(body.action || '');
    if (preAction === 'appendClientLogs') {
      // Đã tắt ghi log Google Drive để tối ưu hiệu năng hệ thống
      return jsonResponse({ok: true, data: {written: 0, dropped: 0, disabled: true}});
    }

    lock.waitLock(10000);
    lockAcquired = true;

    const action = String(body.action || '');
    const {familiesSheet, versionsSheet, usersSheet, appConfigSheet} =
      ensureDatabase();
    const nowIso = new Date().toISOString();

    if (action === 'saveAppConfig') {
      const auth = authenticateRequestToken(
        usersSheet,
        body.token,
        'super_admin',
      );
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const current = readGlobalAppConfig(appConfigSheet).config;
      const merged = {
        shipmentColumnConfig: body.shipmentColumnConfig
          ? Object.assign(
              {},
              current.shipmentColumnConfig,
              body.shipmentColumnConfig,
            )
          : current.shipmentColumnConfig,
        orderPacking: body.orderPacking
          ? Object.assign({}, current.orderPacking, body.orderPacking)
          : current.orderPacking,
      };
      const saved = writeGlobalAppConfig(appConfigSheet, merged, nowIso);
      return jsonResponse({
        ok: true,
        data: {
          shipmentColumnConfig: saved.config.shipmentColumnConfig,
          orderPacking: saved.config.orderPacking,
          updatedAt: saved.updatedAt,
        },
      });
    }

    if (action === 'login') {
      const username = String(body.username || '')
        .trim()
        .toLowerCase();
      const password = String(body.password || '');
      if (!username || !password) {
        return jsonResponse({ok: false, error: 'MISSING_CREDENTIALS'});
      }
      const failState = readLoginFailState(username);
      if (failState.lockedUntil && Date.now() < failState.lockedUntil) {
        return jsonResponse({ok: false, error: 'TOO_MANY_ATTEMPTS'});
      }
      const user = findUserByUsername(usersSheet, username);
      if (!user || !verifyPassword(password, user.password_hash)) {
        const nextFail = recordLoginFailure(username);
        return jsonResponse({
          ok: false,
          error: nextFail.locked ? 'TOO_MANY_ATTEMPTS' : 'INVALID_CREDENTIALS',
        });
      }
      if (String(user.status || 'active').toLowerCase() !== 'active') {
        return jsonResponse({ok: false, error: 'USER_DISABLED'});
      }
      clearLoginFailures(username);
      usersSheet.getRange(user._rowNumber, 9).setValue(nowIso);
      return jsonResponse({ok: true, data: issueTokenForUser(user)});
    }

    if (action === 'changePassword') {
      const auth = authenticateRequestToken(usersSheet, body.token, false);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const oldPassword = String(body.oldPassword || '');
      const newPassword = String(body.newPassword || '');
      if (!oldPassword || newPassword.length < 6) {
        return jsonResponse({ok: false, error: 'INVALID_NEW_PASSWORD'});
      }
      const user = findUserByUsername(usersSheet, auth.user.username);
      if (!user || !verifyPassword(oldPassword, user.password_hash)) {
        return jsonResponse({ok: false, error: 'WRONG_OLD_PASSWORD'});
      }
      usersSheet
        .getRange(user._rowNumber, 3)
        .setValue(hashPassword(newPassword));
      usersSheet.getRange(user._rowNumber, 8).setValue(nowIso);
      bumpPasswordVersion(auth.user.username);
      return jsonResponse({ok: true, data: {updatedAt: nowIso}});
    }

    if (action === 'createUser') {
      const auth = authenticateRequestToken(usersSheet, body.token, true);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const username = String(body.username || '')
        .trim()
        .toLowerCase();
      const password = String(body.password || '');
      const displayName = String(body.displayName || username).trim();
      const requestedRole = String(body.role || 'user').toLowerCase();
      if (
        requestedRole === 'super_admin' &&
        !isSuperAdminRole(auth.user.role)
      ) {
        return jsonResponse({ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'});
      }
      const role =
        requestedRole === 'super_admin'
          ? 'super_admin'
          : requestedRole === 'admin'
            ? 'admin'
            : 'user';
      if (!username || !/^[a-z0-9._-]{3,32}$/.test(username)) {
        return jsonResponse({ok: false, error: 'INVALID_USERNAME'});
      }
      if (password.length < 6) {
        return jsonResponse({ok: false, error: 'INVALID_NEW_PASSWORD'});
      }
      if (findUserByUsername(usersSheet, username)) {
        return jsonResponse({ok: false, error: 'USERNAME_EXISTS'});
      }
      const newRow = [
        'usr_' + Utilities.getUuid().slice(0, 8),
        username,
        hashPassword(password),
        displayName,
        role,
        'active',
        nowIso,
        nowIso,
        '',
      ];
      usersSheet.appendRow(newRow);
      return jsonResponse({
        ok: true,
        data: {
          user: {
            userId: newRow[0],
            username: newRow[1],
            displayName: newRow[3],
            role: newRow[4],
            status: newRow[5],
            createdAt: nowIso,
            updatedAt: nowIso,
            lastLoginAt: '',
          },
        },
      });
    }

    if (action === 'updateUserStatus') {
      const auth = authenticateRequestToken(usersSheet, body.token, true);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const targetUsername = String(body.username || '')
        .trim()
        .toLowerCase();
      const nextStatus =
        String(body.status || '').toLowerCase() === 'disabled'
          ? 'disabled'
          : 'active';
      const target = findUserByUsername(usersSheet, targetUsername);
      if (!target) {
        return jsonResponse({ok: false, error: 'USER_NOT_FOUND'});
      }
      if (targetUsername === auth.user.username && nextStatus === 'disabled') {
        return jsonResponse({ok: false, error: 'CANNOT_DISABLE_SELF'});
      }
      if (isAdminRole(target.role) && !isSuperAdminRole(auth.user.role)) {
        return jsonResponse({ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'});
      }
      usersSheet.getRange(target._rowNumber, 6).setValue(nextStatus);
      usersSheet.getRange(target._rowNumber, 8).setValue(nowIso);
      return jsonResponse({
        ok: true,
        data: {username: targetUsername, status: nextStatus, updatedAt: nowIso},
      });
    }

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

      const versionActualHeaders = getSheetHeaders(
        versionsSheet,
        VERSION_HEADERS,
      );
      const versionRows = versions.map((v) => {
        const obj = {
          version_id: String(v.versionId || 'ver_' + Utilities.getUuid()),
          family_id: String(v.familyId || ''),
          version: Number(v.version) || 1,
          source_type: String(v.sourceType || 'default'),
          change_note: String(v.changeNote || ''),
          schema_json: stringifySchemaChecked(v.schema),
          raw_file_url: String(v.rawFileUrl || ''),
          created_by: String(v.createdBy || 'System'),
          created_by_email: getCallerGoogleEmail(v.createdByEmail),
          created_at: toIsoOrString(v.createdAt) || nowIso,
        };
        return versionActualHeaders.map((h) =>
          obj[h] !== undefined ? obj[h] : '',
        );
      });

      if (familyRows.length > 0) {
        familiesSheet
          .getRange(2, 1, familyRows.length, FAMILY_HEADERS.length)
          .setValues(familyRows);
      }
      if (versionRows.length > 0) {
        versionsSheet
          .getRange(2, 1, versionRows.length, versionActualHeaders.length)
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
      const createdByEmail = getCallerGoogleEmail(body.createdByEmail);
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

      // Server computes next version atomically under ScriptLock & uses UUID versionId.
      // Respect client's requested version as a floor so an unsynced local v1 + online v2
      // never collapses into two v1 rows, while concurrent saves still bump to v(N+1).
      const versions = readRowsAsObjects(versionsSheet, VERSION_HEADERS);
      const maxVerInSheet = versions
        .filter((v) => String(v.family_id) === familyId)
        .reduce((max, v) => Math.max(max, Number(v.version) || 0), 0);
      const latestFromFamily = existingFamily
        ? Number(existingFamily.latest_version) || 0
        : 0;
      const requestedVersionRaw = Math.floor(Number(body.version) || 0);
      const requestedFloor =
        Number.isFinite(requestedVersionRaw) && requestedVersionRaw > 0
          ? requestedVersionRaw - 1
          : 0;
      const nextVersion =
        Math.max(maxVerInSheet, latestFromFamily, requestedFloor) + 1;
      const requestedVersionId = String(body.versionId || '').trim();
      const idAlreadyTaken =
        requestedVersionId &&
        versions.some((v) => String(v.version_id) === requestedVersionId);
      const versionId =
        requestedVersionId && !idAlreadyTaken
          ? requestedVersionId
          : 'ver_' + Utilities.getUuid();

      const driveResult = saveRawFileToDrive(
        body.rawFileBase64,
        body.rawFileName,
        body.rawFileMimeType,
      );

      appendObjectRow(versionsSheet, VERSION_HEADERS, {
        version_id: versionId,
        family_id: familyId,
        version: nextVersion,
        source_type: sourceType,
        change_note: changeNote,
        schema_json: schemaJson,
        raw_file_url: driveResult.url,
        created_by: createdBy,
        created_by_email: createdByEmail,
        created_at: nowIso,
      });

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
          createdByEmail: createdByEmail,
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

    if (action === 'deleteVersion') {
      const auth = authenticateRequestToken(usersSheet, body.token, true);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
      const familyId = String(body.familyId || '').trim();
      const versionId = String(body.versionId || '').trim();
      if (!familyId || !versionId) {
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
      const familyVersions = versions.filter(
        (v) => String(v.family_id) === familyId,
      );
      const targetVersion = familyVersions.find(
        (v) => String(v.version_id) === versionId,
      );
      if (!targetVersion) {
        return jsonResponse({ok: false, error: 'VERSION_NOT_FOUND'});
      }
      if (familyVersions.length <= 1) {
        return jsonResponse({ok: false, error: 'CANNOT_DELETE_LAST_VERSION'});
      }

      versionsSheet.deleteRow(targetVersion._rowNumber);

      const remaining = familyVersions
        .filter((v) => String(v.version_id) !== versionId)
        .sort(function (a, b) {
          const dv = (Number(b.version) || 0) - (Number(a.version) || 0);
          if (dv !== 0) return dv;
          return String(b.created_at || '').localeCompare(
            String(a.created_at || ''),
          );
        });

      const nextLatestVersion = Number(remaining[0].version) || 1;
      const wasActive =
        String(existingFamily.active_version_id || '') === versionId;
      const nextActiveVersionId = wasActive
        ? String(remaining[0].version_id)
        : String(existingFamily.active_version_id || remaining[0].version_id);

      familiesSheet
        .getRange(existingFamily._rowNumber, 4, 1, 3)
        .setValues([[nextActiveVersionId, nextLatestVersion, nowIso]]);

      return jsonResponse({
        ok: true,
        data: {
          familyId: familyId,
          deletedVersionId: versionId,
          deletedVersionNumber: Number(targetVersion.version) || 0,
          activeVersionId: nextActiveVersionId,
          latestVersion: nextLatestVersion,
          updatedAt: nowIso,
        },
      });
    }

    if (action === 'deleteFamily') {
      const auth = authenticateRequestToken(usersSheet, body.token, true);
      if (!auth.ok) {
        return jsonResponse({ok: false, error: auth.error});
      }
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
