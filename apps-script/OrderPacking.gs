/**
 * DeliveryHub — Google Apps Script Backend cho module Order Packing
 * ==================================================================
 * Đọc trực tiếp 2 sheet "A1" (Master quy cách đóng gói) và "Plan ship"
 * từ chính file Google Sheets nội bộ của bạn (không cần mở chia sẻ Public).
 *
 * File này ĐỘC LẬP với apps-script/Code.gs (Kho Template), nên có thể gắn
 * trực tiếp vào file Google Sheets Order Packing mà không ảnh hưởng hệ thống
 * Template cũ.
 *
 * HƯỚNG DẪN CÀI ĐẶT TỪNG BƯỚC (chỉ làm 1 lần):
 * 1. Mở file Google Sheets Order Packing của bạn.
 * 2. Vào menu: Extensions (Tiện ích mở rộng) → Apps Script.
 * 3. Xóa code mặc định trong Code.gs, dán toàn bộ nội dung file này vào → Ctrl+S.
 * 4. (Khuyến nghị bảo mật) Vào Project Settings (bánh răng) → Script Properties → Add:
 *    - API_KEY        : Khóa bí mật bất kỳ (nếu đặt, web phải nhập đúng API Key này).
 *    - SPREADSHEET_ID : (Tùy chọn) Chỉ cần đặt nếu gắn script ở file khác.
 * 5. Nhấn Deploy (Triển khai) → New deployment (Bản triển khai mới):
 *    - Select type    : Web app
 *    - Execute as     : Me (Tôi)
 *    - Who has access : Anyone (Bất kỳ ai) — để trình duyệt fetch không bị chặn CORS/OAuth.
 * 6. Cấp quyền đọc Google Sheets → copy đường dẫn Web App URL (dạng https://script.google.com/macros/s/.../exec).
 * 7. Trên DeliveryHub → Order Packing → bấm "Google Sheets" → dán URL (và API Key nếu có) → bấm "Tải dữ liệu".
 *
 * Lưu ý: Sau mỗi lần chỉnh sửa file này, vào Deploy → Manage deployments → Edit → New version.
 */

const DEFAULT_A1_SHEET = 'A1';
const DEFAULT_PLAN_SHEET = 'Plan ship';
const DEFAULT_PK_SHEET = 'Check sheet PK';
const CONFIG_SHEET_NAME = '_AppConfig';
const MODELS_SHEET_NAME = '_Models';
const MAPPING_CONFIG_KEY = 'orderPackingColumnMapping';
const CACHE_TTL_METADATA_SEC = 300; // 5 phút cho metadata (_Models, _AppConfig) — không cache dữ liệu nghiệp vụ
const CACHE_KEY_MODELS_PREFIX = 'op_models_v1_';
const CACHE_KEY_APP_CONFIG_PREFIX = 'op_app_config_v1_';

// Memoization trong phạm vi 1 lần thực thi doGet/doPost để tránh gọi openById trùng lặp
let _openSsMemo = {};

function getScriptCacheSafe() {
  try {
    if (
      typeof CacheService !== 'undefined' &&
      CacheService &&
      typeof CacheService.getScriptCache === 'function'
    ) {
      return CacheService.getScriptCache();
    }
  } catch (err) {
    // Bỏ qua nếu môi trường không hỗ trợ CacheService
  }
  return null;
}

function readCacheJson(key) {
  const cache = getScriptCacheSafe();
  if (!cache || !key) return null;
  try {
    const raw = cache.get(key);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (err) {
    return null;
  }
}

function writeCacheJson(key, value, ttlSec) {
  const cache = getScriptCacheSafe();
  if (!cache || !key) return false;
  try {
    const raw = JSON.stringify(value);
    if (raw.length > 95000) return false; // Giới hạn 100KB/key của Apps Script CacheService
    cache.put(key, raw, ttlSec || CACHE_TTL_METADATA_SEC);
    return true;
  } catch (err) {
    return false;
  }
}

function invalidateCacheKey(key) {
  const cache = getScriptCacheSafe();
  if (!cache || !key) return;
  try {
    cache.remove(key);
  } catch (err) {
    // Không chặn luồng ghi nếu xóa cache lỗi
  }
}

function getSpreadsheetIdSafe(ss) {
  try {
    return ss && typeof ss.getId === 'function' ? String(ss.getId() || '') : '';
  } catch (err) {
    return '';
  }
}

function openSpreadsheetByIdCached(id) {
  const cleanId = String(id || '').trim();
  if (!cleanId) return null;
  if (_openSsMemo[cleanId]) {
    return _openSsMemo[cleanId];
  }
  const ss = SpreadsheetApp.openById(cleanId);
  if (ss) {
    _openSsMemo[cleanId] = ss;
    const actualId = getSpreadsheetIdSafe(ss);
    if (actualId) _openSsMemo[actualId] = ss;
  }
  return ss;
}

function resetRuntimeCaches() {
  _openSsMemo = {};
}

/**
 * Gom các cột rời rạc {colIndex: value} thành các đoạn liền kề để ghi bằng setValues()
 * thay vì nhiều lệnh setValue() lẻ — TUYỆT ĐỐI không chạm vào các cột công thức nằm ở giữa.
 */
function buildContiguousColSegments(colValueMap) {
  const cols = Object.keys(colValueMap)
    .map(function (k) {
      return Number(k);
    })
    .filter(function (c) {
      return !isNaN(c) && c >= 1;
    })
    .sort(function (a, b) {
      return a - b;
    });
  const segments = [];
  for (let i = 0; i < cols.length; i++) {
    const col = cols[i];
    const val = colValueMap[col];
    const lastSeg = segments.length > 0 ? segments[segments.length - 1] : null;
    if (lastSeg && col === lastSeg.endCol + 1) {
      lastSeg.endCol = col;
      lastSeg.values.push(val);
    } else {
      segments.push({startCol: col, endCol: col, values: [val]});
    }
  }
  return segments;
}

function writeContiguousCells(sheet, rowNum, colValueMap) {
  const segments = buildContiguousColSegments(colValueMap);
  for (let i = 0; i < segments.length; i++) {
    const seg = segments[i];
    sheet
      .getRange(rowNum, seg.startCol, 1, seg.values.length)
      .setValues([seg.values]);
  }
  return segments.length;
}

const DEFAULT_COLUMN_MAPPING = {
  dcSource: {
    shipDate: 'Ship Date, Pick up date, Ngày ship, Date',
    sku: 'GPN, Mã hàng, SKU, SKU ID',
    qty: "SHIPPING QTY, Q'ty, Total Qty, Qty",
    dn: 'DN, DN No, DN#, Delivery Note',
    remark: 'SW, REMARK, Note',
    country: 'Destination country, Country, Thị trường, Market',
    forwarder: 'Fowarder, Forwarder, Carrier',
    ncuCu: 'CU/NCU, NCU/CU',
  },
  planDest: {
    minDataRow: 3,
    shipDate: 'D',
    sku: 'H',
    qty: 'I',
    dn: 'J',
    remark: 'K',
    country: 'L',
    forwarder: 'M',
    ncuCu: 'V',
  },
  pkDest: {
    sheetName: DEFAULT_PK_SHEET,
    minDataRow: 6,
    dn: 'H',
    palletQty: 'O',
  },
};

function normalizeColLetter(val) {
  const cleaned = String(val == null ? '' : val)
    .trim()
    .toUpperCase()
    .replace(/[^A-Z]/g, '');
  return /^[A-Z]{1,3}$/.test(cleaned) ? cleaned : '';
}

function colLetterToIndex(letter) {
  const norm = normalizeColLetter(letter);
  if (!norm) return -1;
  let num = 0;
  for (let i = 0; i < norm.length; i++) {
    num = num * 26 + (norm.charCodeAt(i) - 64);
  }
  return num; // 1-indexed
}

function normalizeColumnMapping(input) {
  const src = input && typeof input === 'object' ? input : {};
  const dcIn =
    src.dcSource && typeof src.dcSource === 'object' ? src.dcSource : {};
  const planIn =
    src.planDest && typeof src.planDest === 'object' ? src.planDest : {};
  const pkIn = src.pkDest && typeof src.pkDest === 'object' ? src.pkDest : {};

  const fields = [
    'shipDate',
    'sku',
    'qty',
    'dn',
    'remark',
    'country',
    'forwarder',
    'ncuCu',
  ];
  const dcSource = {};
  const planDest = {
    minDataRow: Math.max(
      2,
      parseInt(planIn.minDataRow, 10) ||
        DEFAULT_COLUMN_MAPPING.planDest.minDataRow,
    ),
  };

  for (let i = 0; i < fields.length; i++) {
    const k = fields[i];
    const rawAlias = dcIn[k];
    dcSource[k] =
      rawAlias !== undefined &&
      rawAlias !== null &&
      String(rawAlias).trim() !== ''
        ? Array.isArray(rawAlias)
          ? rawAlias.join(', ')
          : String(rawAlias).trim()
        : DEFAULT_COLUMN_MAPPING.dcSource[k];

    planDest[k] =
      normalizeColLetter(planIn[k]) || DEFAULT_COLUMN_MAPPING.planDest[k];
  }

  const pkDest = {
    sheetName:
      String(pkIn.sheetName == null ? '' : pkIn.sheetName).trim() ||
      DEFAULT_COLUMN_MAPPING.pkDest.sheetName,
    minDataRow: Math.max(
      2,
      parseInt(pkIn.minDataRow, 10) || DEFAULT_COLUMN_MAPPING.pkDest.minDataRow,
    ),
    dn: normalizeColLetter(pkIn.dn) || DEFAULT_COLUMN_MAPPING.pkDest.dn,
    palletQty:
      normalizeColLetter(pkIn.palletQty) ||
      DEFAULT_COLUMN_MAPPING.pkDest.palletQty,
  };

  return {dcSource: dcSource, planDest: planDest, pkDest: pkDest};
}

function buildMappingConfigKey(modelKey) {
  const mk = cleanCellText(modelKey)
    .toUpperCase()
    .replace(/[^A-Z0-9_]+/g, '');
  return mk ? MAPPING_CONFIG_KEY + ':' + mk : MAPPING_CONFIG_KEY + ':default';
}

function readAppConfigMap(ss) {
  if (!ss) return {};
  const ssId = getSpreadsheetIdSafe(ss);
  const cacheKey = ssId ? CACHE_KEY_APP_CONFIG_PREFIX + ssId : '';
  if (cacheKey) {
    const cached = readCacheJson(cacheKey);
    if (cached && typeof cached === 'object' && !Array.isArray(cached)) {
      return cached;
    }
  }

  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return {};
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  const map = {};
  for (let i = 0; i < values.length; i++) {
    const k = String(values[i][0] || '').trim();
    if (!k) continue;
    const rawJson = String(values[i][1] || '').trim();
    const updatedAt =
      values[i][2] instanceof Date
        ? values[i][2].toISOString()
        : String(values[i][2] || '').trim();
    if (rawJson && !map[k]) {
      map[k] = {rawJson: rawJson, updatedAt: updatedAt};
    }
  }
  if (cacheKey && Object.keys(map).length > 0) {
    writeCacheJson(cacheKey, map, CACHE_TTL_METADATA_SEC);
  }
  return map;
}

function readMappingEntryByKeys(ss, candidateKeys, preloadedMap) {
  if (!ss || !candidateKeys || candidateKeys.length === 0) return null;
  const map = preloadedMap || readAppConfigMap(ss);
  for (let k = 0; k < candidateKeys.length; k++) {
    const wanted = candidateKeys[k];
    const entry = map[wanted];
    if (entry && entry.rawJson) {
      try {
        const parsed = JSON.parse(entry.rawJson);
        return {
          mapping: normalizeColumnMapping(parsed),
          key: wanted,
          updatedAt: entry.updatedAt || '',
        };
      } catch (err) {
        Logger.log('Invalid column mapping JSON in _AppConfig: ' + err);
      }
    }
  }
  return null;
}

/**
 * 4 tầng ưu tiên đọc cấu hình mapping cột (tất cả tập trung tại DB chung để file từng model luôn sạch):
 *   1. orderPackingColumnMapping:<MODEL_KEY> trong DB chung (_AppConfig của Code.gs)
 *   2. orderPackingColumnMapping:default (hoặc key cũ orderPackingColumnMapping) trong DB chung
 *   3. orderPackingColumnMapping trong chính file model (tương thích ngược với CGY4 cũ)
 *   4. DEFAULT_COLUMN_MAPPING trong code
 */
function readColumnMappingFromSheet(targetSs, modelKey, registrySs) {
  const mk = cleanCellText(modelKey)
    .toUpperCase()
    .replace(/[^A-Z0-9_]+/g, '');
  const regSs = registrySs || null;

  if (regSs) {
    const regMap = readAppConfigMap(regSs);
    if (mk) {
      const exactMatch = readMappingEntryByKeys(
        regSs,
        [MAPPING_CONFIG_KEY + ':' + mk],
        regMap,
      );
      if (exactMatch) {
        return {
          mapping: exactMatch.mapping,
          source: 'sheet',
          scope: 'model',
          configKey: exactMatch.key,
          updatedAt: exactMatch.updatedAt,
        };
      }
    }
    const defaultMatch = readMappingEntryByKeys(
      regSs,
      [MAPPING_CONFIG_KEY + ':default', MAPPING_CONFIG_KEY],
      regMap,
    );
    if (defaultMatch) {
      return {
        mapping: defaultMatch.mapping,
        source: 'sheet',
        scope: 'default',
        configKey: defaultMatch.key,
        updatedAt: defaultMatch.updatedAt,
      };
    }
  }

  // Fallback tương thích ngược nếu cấu hình cũ vẫn nằm trong file model (VD: P26 CGY4 Order Packing)
  const regId = getSpreadsheetIdSafe(regSs);
  const targetId = getSpreadsheetIdSafe(targetSs);
  const isSameSs = Boolean(regId && targetId && regId === targetId);
  if (!isSameSs) {
    const localKeys = mk
      ? [MAPPING_CONFIG_KEY + ':' + mk, MAPPING_CONFIG_KEY]
      : [MAPPING_CONFIG_KEY];
    const localMatch = readMappingEntryByKeys(targetSs, localKeys);
    if (localMatch) {
      const isSeparateRegistry = Boolean(regSs && targetSs && !isSameSs);
      return {
        mapping: localMatch.mapping,
        source: isSeparateRegistry ? 'legacy_model_sheet' : 'sheet',
        scope: isSeparateRegistry ? 'legacy' : 'model',
        configKey: localMatch.key,
        updatedAt: localMatch.updatedAt,
      };
    }
  }

  return {
    mapping: normalizeColumnMapping(DEFAULT_COLUMN_MAPPING),
    source: 'default',
    scope: 'code',
    configKey: '',
    updatedAt: '',
  };
}

function saveColumnMappingToSheet(
  targetSs,
  inputMapping,
  modelKey,
  registrySs,
) {
  const destSs = registrySs || targetSs;
  const mapping = normalizeColumnMapping(inputMapping);
  const nowIso = new Date().toISOString();
  const jsonStr = JSON.stringify(mapping);
  const mk = cleanCellText(modelKey)
    .toUpperCase()
    .replace(/[^A-Z0-9_]+/g, '');
  const configKey = registrySs ? buildMappingConfigKey(mk) : MAPPING_CONFIG_KEY;
  const note = mk
    ? 'Mapping cột DC <-> Plan ship <-> PK riêng cho model ' + mk
    : 'Mapping cột mặc định dùng chung cho mọi model Order Packing';

  let sheet = destSs.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = destSs.insertSheet(CONFIG_SHEET_NAME);
    sheet
      .getRange(1, 1, 1, 4)
      .setValues([['key', 'value', 'updatedAt', 'note']]);
    sheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 260);
    sheet.setColumnWidth(2, 520);
    sheet.setColumnWidth(3, 180);
    sheet.setColumnWidth(4, 340);
  }

  const lastRow = sheet.getLastRow();
  let targetRow = -1;
  if (lastRow >= 2) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === configKey) {
        targetRow = i + 2;
        break;
      }
    }
  }

  if (targetRow === -1) {
    targetRow = Math.max(2, lastRow + 1);
  }
  sheet
    .getRange(targetRow, 1, 1, 4)
    .setValues([[configKey, jsonStr, nowIso, note]]);

  const destId = getSpreadsheetIdSafe(destSs);
  if (destId) invalidateCacheKey(CACHE_KEY_APP_CONFIG_PREFIX + destId);

  return {
    mapping: mapping,
    source: 'sheet',
    scope: mk ? 'model' : 'default',
    configKey: configKey,
    updatedAt: nowIso,
  };
}

/**
 * Tạo danh sách dải cột công thức [[startCol, endCol], ...] từ 1..totalCols
 * loại trừ toàn bộ các cột input đã cấu hình (để không bao giờ đè lên cột input).
 */
function buildFormulaRangesExcludingCols(totalCols, excludedCols) {
  const excludedSet = {};
  for (let i = 0; i < excludedCols.length; i++) {
    if (excludedCols[i] >= 1) excludedSet[excludedCols[i]] = true;
  }
  const ranges = [];
  let start = -1;
  for (let c = 1; c <= totalCols; c++) {
    if (!excludedSet[c]) {
      if (start === -1) start = c;
    } else if (start !== -1) {
      ranges.push([start, c - 1]);
      start = -1;
    }
  }
  if (start !== -1) {
    ranges.push([start, totalCols]);
  }
  return ranges;
}

// Bảng 18 màu pastel dễ nhìn (lấy cảm hứng từ các palette thịnh hành trên Coolors.co),
// hard-code sẵn để không cần gọi mạng ngoài (an toàn trong mạng nội bộ công ty).
// Tất cả đều có độ tương phản tốt với chữ đen và chữ đỏ "Non Full Pallet".
const MULTI_PALLET_COLORS = [
  '#D8F3DC', // 01. Mint Sage
  '#D6E6F2', // 02. Powder Sky
  '#FFF3B0', // 03. Soft Butter
  '#E6DDF7', // 04. Soft Lavender
  '#FDE2C4', // 05. Warm Apricot
  '#CBEAE5', // 06. Seafoam Teal
  '#E8F0C8', // 07. Pistachio Cream
  '#DBE7FF', // 08. Periwinkle Mist
  '#F7E4D4', // 09. Warm Sand
  '#CEF0FA', // 10. Ice Cyan
  '#F2DFF2', // 11. Soft Lilac
  '#FDF0C4', // 12. Vanilla Gold
  '#D5ECD4', // 13. Matcha Pastel
  '#E0E4F5', // 14. Cool Iris
  '#F5E1CE', // 15. Soft Peach
  '#D3ECE8', // 16. Eucalyptus
  '#EDF1D6', // 17. Soft Olive
  '#DCEAF7', // 18. Glacier Blue
];

function buildPalletGroupKey(sku, dn) {
  const cleanSku = String(sku == null ? '' : sku)
    .trim()
    .toUpperCase();
  const cleanDn = String(dn == null ? '' : dn)
    .trim()
    .toUpperCase();
  if (cleanSku && cleanDn) return cleanSku + '|' + cleanDn;
  return cleanSku || cleanDn || '';
}

/**
 * Tô màu nền cho các nhóm SKU + DN có từ 2 pallet trở lên trong Check sheet PK
 * (phạm vi cột E:R = 5..18, giữ nguyên màu cột A, B "TRUE", C, D "NO").
 * Luân phiên màu pastel dễ nhìn để 2 nhóm liền nhau không bao giờ trùng màu.
 */
function applyMultiPalletColors(sheet, startRow, pkRows, prevRow) {
  const count = pkRows.length;
  if (count <= 0) return 0;

  // Đếm số pallet của mỗi nhóm SKU + DN (fallback theo DN nếu payload thiếu SKU)
  const counts = {};
  const keys = [];
  for (let i = 0; i < count; i++) {
    const k = buildPalletGroupKey(pkRows[i].sku, pkRows[i].dn);
    keys.push(k);
    if (k) counts[k] = (counts[k] || 0) + 1;
  }

  // Kiểm tra màu của dòng ngay phía trên để nhóm đầu tiên đợt mới không trùng màu đợt trước
  const paletteLen = MULTI_PALLET_COLORS.length;
  let colorCursor = Math.floor(Math.random() * paletteLen);
  if (prevRow && prevRow >= 6) {
    const prevHex = String(
      sheet.getRange(prevRow, 5, 1, 1).getBackground() || '',
    ).toUpperCase();
    for (let p = 0; p < paletteLen; p++) {
      if (MULTI_PALLET_COLORS[p].toUpperCase() === prevHex) {
        colorCursor = (p + 1) % paletteLen;
        break;
      }
    }
  }

  // Gán màu riêng cho từng nhóm có > 1 pallet
  const groupColorMap = {};
  let coloredGroups = 0;
  for (let i = 0; i < count; i++) {
    const k = keys[i];
    if (!k || counts[k] < 2) continue;
    if (!groupColorMap[k]) {
      groupColorMap[k] = MULTI_PALLET_COLORS[colorCursor % paletteLen];
      colorCursor++;
      coloredGroups++;
    }
  }

  // Tạo ma trận màu 14 cột (E:R) và ghi 1 lần duy nhất cho nhanh
  const numCols = 14; // E(5) .. R(18)
  const bgMatrix = [];
  for (let i = 0; i < count; i++) {
    const k = keys[i];
    const color = k && groupColorMap[k] ? groupColorMap[k] : null;
    const rowColors = [];
    for (let c = 0; c < numCols; c++) {
      rowColors.push(color);
    }
    bgMatrix.push(rowColors);
  }

  sheet.getRange(startRow, 5, count, numCols).setBackgrounds(bgMatrix);
  return coloredGroups;
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function getScriptConfig() {
  const props = PropertiesService.getScriptProperties();
  return {
    apiKey: (props.getProperty('API_KEY') || '').trim(),
    spreadsheetId: (props.getProperty('SPREADSHEET_ID') || '').trim(),
    registrySpreadsheetId: (
      props.getProperty('REGISTRY_SPREADSHEET_ID') || ''
    ).trim(),
    jwtSecret: (props.getProperty('JWT_SECRET') || '').trim(),
  };
}

function base64UrlEncodeBytes(bytes) {
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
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

function readUsersStatusMapCached_(registrySs) {
  if (!registrySs) return null;
  const regId = getSpreadsheetIdSafe(registrySs);
  const cacheKey = regId ? 'op_users_status_v1_' + regId : '';
  if (cacheKey) {
    const cached = readCacheJson(cacheKey);
    if (cached && typeof cached === 'object' && !Array.isArray(cached)) {
      return cached;
    }
  }
  const usersSheet =
    typeof registrySs.getSheetByName === 'function'
      ? registrySs.getSheetByName('Users')
      : null;
  if (!usersSheet || usersSheet.getLastRow() < 2) return null;
  const lastRow = usersSheet.getLastRow();
  const rows = usersSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const map = {};
  for (let i = 0; i < rows.length; i++) {
    const uname = String(rows[i][1] || '')
      .trim()
      .toLowerCase();
    if (!uname) continue;
    map[uname] = {
      role: String(rows[i][4] || 'user')
        .trim()
        .toLowerCase(),
      status: String(rows[i][5] || 'active')
        .trim()
        .toLowerCase(),
    };
  }
  if (cacheKey) {
    writeCacheJson(cacheKey, map, 30);
  }
  return map;
}

function verifyAdminJwt(token) {
  const {jwtSecret} = getScriptConfig();
  if (!jwtSecret) {
    return {ok: false, error: 'JWT_SECRET_NOT_CONFIGURED'};
  }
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
      Utilities.computeHmacSha256Signature(signingInput, jwtSecret),
    );
    if (!constantTimeEqual(expectedSig, parts[2])) {
      return {ok: false, error: 'TOKEN_INVALID'};
    }
    const payload = JSON.parse(base64UrlDecodeString(parts[1]));
    const nowSec = Math.floor(Date.now() / 1000);
    if (!payload || !payload.exp || nowSec >= Number(payload.exp)) {
      return {ok: false, error: 'TOKEN_EXPIRED'};
    }
    const payloadRole = String(payload.role || '').toLowerCase();
    if (payloadRole !== 'admin' && payloadRole !== 'super_admin') {
      return {ok: false, error: 'FORBIDDEN_ADMIN_ONLY'};
    }
    // Đối chiếu trạng thái active & quyền mới nhất từ tab Users (cache 30s) để chặn ngay admin vừa bị khóa/hạ quyền
    try {
      const uname = String(payload.username || '')
        .trim()
        .toLowerCase();
      if (uname) {
        const regSs = openRegistrySpreadsheet();
        const usersMap = readUsersStatusMapCached_(regSs);
        if (usersMap && usersMap[uname]) {
          const liveUser = usersMap[uname];
          if (liveUser.status !== 'active') {
            return {ok: false, error: 'USER_DISABLED_OR_NOT_FOUND'};
          }
          if (liveUser.role !== 'admin' && liveUser.role !== 'super_admin') {
            return {ok: false, error: 'FORBIDDEN_ADMIN_ONLY'};
          }
        }
        const pwdVerRaw = PropertiesService.getScriptProperties().getProperty(
          'PWD_VER_' + uname,
        );
        if (pwdVerRaw && Number(payload.pv || 0) < (Number(pwdVerRaw) || 0)) {
          return {ok: false, error: 'TOKEN_INVALID'};
        }
      }
    } catch (checkErr) {
      // Bỏ qua nếu registry không gắn tab Users (đảm bảo tương thích ngược standalone deployment)
    }
    return {ok: true, payload: payload};
  } catch (err) {
    return {ok: false, error: 'TOKEN_INVALID'};
  }
}

function isAuthorized(providedKey) {
  const {apiKey} = getScriptConfig();
  if (!apiKey) return true;
  return String(providedKey || '').trim() === apiKey;
}

function openRegistrySpreadsheet() {
  const cfg = getScriptConfig();
  const regId = extractSpreadsheetIdGs(cfg.registrySpreadsheetId);
  if (regId) {
    return openSpreadsheetByIdCached(regId);
  }
  if (cfg.spreadsheetId) {
    return openSpreadsheetByIdCached(cfg.spreadsheetId);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  const activeId = getSpreadsheetIdSafe(active);
  if (activeId) _openSsMemo[activeId] = active;
  return active;
}

/**
 * Hàm chạy 1 lần trong Apps Script Editor (sau khi đặt REGISTRY_SPREADSHEET_ID trỏ tới file DB chung của Code.gs)
 * để chuyển toàn bộ tab _Models và cấu hình mapping _AppConfig từ file cũ (P26 CGY4 Order Packing)
 * sang DB chung. An toàn khi chạy nhiều lần (idempotent — không tạo dòng trùng).
 */
function migrateLegacyRegistryToCentralDb() {
  const cfg = getScriptConfig();
  const regId = extractSpreadsheetIdGs(cfg.registrySpreadsheetId);
  if (!regId) {
    throw new Error(
      'Hãy đặt Script Property REGISTRY_SPREADSHEET_ID (ID file Google Sheets DB chung của Code.gs) trước khi chạy.',
    );
  }
  const legacySs = cfg.spreadsheetId
    ? openSpreadsheetByIdCached(cfg.spreadsheetId)
    : SpreadsheetApp.getActiveSpreadsheet();
  const centralSs = openSpreadsheetByIdCached(regId);
  if (!legacySs || legacySs.getId() === centralSs.getId()) {
    return {
      ok: true,
      migratedModels: 0,
      migratedMapping: false,
      message: 'Nguồn và đích trùng nhau.',
    };
  }

  // Đảm bảo tab _Models ở DB chung được tạo trống (không tự seed nhầm ID của SHIPPING[G] vào P26_CGY4)
  ensureModelsSheet(centralSs, true);

  const legacyModels = readModelsFromRegistry(legacySs);
  let migratedModels = 0;
  for (let i = 0; i < legacyModels.length; i++) {
    const m = legacyModels[i];
    const res = upsertModelInRegistry(centralSs, {
      mode: 'create',
      project: m.project,
      modelName: m.modelName,
      spreadsheetId: m.spreadsheetId || legacySs.getId(),
      a1SheetName: m.a1SheetName,
      planSheetName: m.planSheetName,
      pkSheetName: m.pkSheetName,
      status: m.status,
      color: m.color,
    });
    if (res.ok) migratedModels++;
  }

  let migratedMapping = false;
  const legacyMapping = readMappingEntryByKeys(legacySs, [MAPPING_CONFIG_KEY]);
  if (legacyMapping) {
    saveColumnMappingToSheet(centralSs, legacyMapping.mapping, '', centralSs);
    migratedMapping = true;
  }

  return {
    ok: true,
    migratedModels: migratedModels,
    migratedMapping: migratedMapping,
    centralSpreadsheetName: centralSs.getName(),
  };
}

function extractSpreadsheetIdGs(input) {
  const raw = String(input == null ? '' : input).replace(/[\s\u00A0]+/g, '');
  if (!raw || /^[=+\-@]/.test(raw)) return '';
  const m = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{15,})/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,120}$/.test(raw) && !/^https?:/i.test(raw)) return raw;
  return '';
}

function openTargetSpreadsheet(overrideSpreadsheetId) {
  const customId = extractSpreadsheetIdGs(overrideSpreadsheetId);
  if (customId) {
    try {
      return openSpreadsheetByIdCached(customId);
    } catch (err) {
      throw new Error(
        'MODEL_SPREADSHEET_ACCESS_DENIED: ' +
          (err && err.message ? err.message : customId),
      );
    }
  }
  return openRegistrySpreadsheet();
}

function buildModelKeyGs(project, modelName) {
  const norm = function (s) {
    return String(s == null ? '' : s)
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[^A-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '');
  };
  const p = norm(project);
  const m = norm(modelName);
  return p && m ? p + '_' + m : '';
}

function makeDefaultLegacyModelGs(registrySs) {
  return {
    modelKey: 'P26_CGY4',
    project: 'P26',
    modelName: 'CGY4',
    spreadsheetId: registrySs ? registrySs.getId() : '',
    a1SheetName: DEFAULT_A1_SHEET,
    planSheetName: DEFAULT_PLAN_SHEET,
    pkSheetName: DEFAULT_PK_SHEET,
    status: 'active',
    color: '#6366f1',
    updatedAt: '',
    isLegacyDefault: true,
  };
}

function ensureModelsSheet(registrySs, skipSeed) {
  let sheet = registrySs.getSheetByName(MODELS_SHEET_NAME);
  if (!sheet) {
    sheet = registrySs.insertSheet(MODELS_SHEET_NAME);
    const header = [
      'modelKey',
      'project',
      'modelName',
      'spreadsheetId',
      'a1SheetName',
      'planSheetName',
      'pkSheetName',
      'status',
      'color',
      'updatedAt',
    ];
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sheet.setFrozenRows(1);

    // Tự seed model mặc định P26 · CGY4 khi chưa có dữ liệu (bỏ qua khi migrate để tránh ghi nhầm ID DB chung)
    if (!skipSeed) {
      const legacy = makeDefaultLegacyModelGs(registrySs);
      sheet
        .getRange(2, 1, 1, header.length)
        .setValues([
          [
            legacy.modelKey,
            legacy.project,
            legacy.modelName,
            legacy.spreadsheetId,
            legacy.a1SheetName,
            legacy.planSheetName,
            legacy.pkSheetName,
            legacy.status,
            legacy.color,
            new Date().toISOString(),
          ],
        ]);
    }
  }
  return sheet;
}

function readModelsFromRegistry(registrySs) {
  const regId = getSpreadsheetIdSafe(registrySs);
  const cacheKey = regId ? CACHE_KEY_MODELS_PREFIX + regId : '';
  if (cacheKey) {
    const cached = readCacheJson(cacheKey);
    if (Array.isArray(cached) && cached.length > 0) {
      return cached;
    }
  }

  const sheet = registrySs.getSheetByName(MODELS_SHEET_NAME);
  if (!sheet) {
    return [makeDefaultLegacyModelGs(registrySs)];
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [makeDefaultLegacyModelGs(registrySs)];
  }
  const vals = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const list = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const modelKey = cleanCellText(r[0]).toUpperCase();
    const project = cleanCellText(r[1]).toUpperCase();
    const modelName = cleanCellText(r[2]);
    const spreadsheetId = extractSpreadsheetIdGs(r[3]);
    if (!modelKey && !modelName) continue;
    list.push({
      modelKey: modelKey || buildModelKeyGs(project, modelName),
      project: project || 'P26',
      modelName: modelName || modelKey,
      spreadsheetId: spreadsheetId || registrySs.getId(),
      a1SheetName: cleanCellText(r[4]) || DEFAULT_A1_SHEET,
      planSheetName: cleanCellText(r[5]) || DEFAULT_PLAN_SHEET,
      pkSheetName: cleanCellText(r[6]) || DEFAULT_PK_SHEET,
      status:
        cleanCellText(r[7]).toLowerCase() === 'archived'
          ? 'archived'
          : 'active',
      color: /^#[0-9a-fA-F]{6}$/.test(cleanCellText(r[8]))
        ? cleanCellText(r[8])
        : '#6366f1',
      updatedAt:
        r[9] instanceof Date ? r[9].toISOString() : cleanCellText(r[9]),
      isLegacyDefault: false,
    });
  }
  if (list.length > 0) {
    if (cacheKey) writeCacheJson(cacheKey, list, CACHE_TTL_METADATA_SEC);
    return list;
  }
  return [makeDefaultLegacyModelGs(registrySs)];
}

function upsertModelInRegistry(registrySs, rawPayload) {
  const raw = rawPayload || {};
  const mode =
    cleanCellText(raw.mode).toLowerCase() === 'update' ? 'update' : 'create';
  const originalKey = cleanCellText(raw.originalKey).toUpperCase();
  const project = cleanCellText(raw.project).toUpperCase();
  const modelName = cleanCellText(raw.modelName);
  const spreadsheetId = extractSpreadsheetIdGs(
    raw.spreadsheetId || raw.spreadsheetUrl,
  );
  const a1SheetName = cleanCellText(raw.a1SheetName) || DEFAULT_A1_SHEET;
  const planSheetName = cleanCellText(raw.planSheetName) || DEFAULT_PLAN_SHEET;
  const pkSheetName = cleanCellText(raw.pkSheetName) || DEFAULT_PK_SHEET;
  const color = /^#[0-9a-fA-F]{6}$/.test(cleanCellText(raw.color))
    ? cleanCellText(raw.color)
    : '#6366f1';
  const status =
    cleanCellText(raw.status).toLowerCase() === 'archived'
      ? 'archived'
      : 'active';

  if (!project || /^[=+\-@]/.test(project) || project.length > 24) {
    return {ok: false, error: 'INVALID_MODEL_DATA: Tên dự án không hợp lệ.'};
  }
  if (!modelName || /^[=+\-@]/.test(modelName) || modelName.length > 40) {
    return {ok: false, error: 'INVALID_MODEL_DATA: Tên Model không hợp lệ.'};
  }
  if (!spreadsheetId) {
    return {ok: false, error: 'INVALID_SPREADSHEET_ID'};
  }
  if (
    /^[=+\-@]/.test(a1SheetName) ||
    /^[=+\-@]/.test(planSheetName) ||
    /^[=+\-@]/.test(pkSheetName)
  ) {
    return {ok: false, error: 'INVALID_MODEL_DATA: Tên sheet không hợp lệ.'};
  }

  const sheet = ensureModelsSheet(registrySs);
  const lastRow = sheet.getLastRow();
  const existing =
    lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 10).getValues() : [];
  const newKey = buildModelKeyGs(project, modelName);

  let targetRow = -1;
  for (let i = 0; i < existing.length; i++) {
    const rk = cleanCellText(existing[i][0]).toUpperCase();
    const rId = extractSpreadsheetIdGs(existing[i][3]);
    if (mode === 'update' && rk === originalKey) {
      targetRow = i + 2;
      continue;
    }
    if (rk === newKey) {
      return {ok: false, error: 'MODEL_EXISTS: ' + project + ' · ' + modelName};
    }
    if (rId && rId === spreadsheetId) {
      return {
        ok: false,
        error:
          'MODEL_SHEET_DUPLICATE: ' +
          cleanCellText(existing[i][1]) +
          ' · ' +
          cleanCellText(existing[i][2]),
      };
    }
  }

  if (mode === 'update' && targetRow === -1) {
    return {ok: false, error: 'MODEL_NOT_FOUND'};
  }

  const nowIso = new Date().toISOString();
  const savedKey = mode === 'update' ? originalKey : newKey;
  const rowVals = [
    savedKey,
    project,
    modelName,
    spreadsheetId,
    a1SheetName,
    planSheetName,
    pkSheetName,
    status,
    color,
    nowIso,
  ];
  const writeRow = targetRow !== -1 ? targetRow : Math.max(2, lastRow + 1);
  sheet.getRange(writeRow, 1, 1, 10).setValues([rowVals]);
  const regId = getSpreadsheetIdSafe(registrySs);
  if (regId) invalidateCacheKey(CACHE_KEY_MODELS_PREFIX + regId);

  return {
    ok: true,
    mode: mode,
    model: {
      modelKey: savedKey,
      project: project,
      modelName: modelName,
      spreadsheetId: spreadsheetId,
      a1SheetName: a1SheetName,
      planSheetName: planSheetName,
      pkSheetName: pkSheetName,
      status: status,
      color: color,
      updatedAt: nowIso,
      isLegacyDefault: false,
    },
    models: readModelsFromRegistry(registrySs),
  };
}

function setModelStatusInRegistry(registrySs, modelKey, nextStatus) {
  const key = cleanCellText(modelKey).toUpperCase();
  const status =
    cleanCellText(nextStatus).toLowerCase() === 'archived'
      ? 'archived'
      : 'active';
  if (!key) return {ok: false, error: 'MODEL_NOT_FOUND'};
  const sheet = ensureModelsSheet(registrySs);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {ok: false, error: 'MODEL_NOT_FOUND'};
  const vals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (cleanCellText(vals[i][0]).toUpperCase() === key) {
      const nowIso = new Date().toISOString();
      sheet.getRange(i + 2, 8, 1, 1).setValue(status);
      sheet.getRange(i + 2, 10, 1, 1).setValue(nowIso);
      const regId = getSpreadsheetIdSafe(registrySs);
      if (regId) invalidateCacheKey(CACHE_KEY_MODELS_PREFIX + regId);
      return {
        ok: true,
        modelKey: key,
        status: status,
        models: readModelsFromRegistry(registrySs),
      };
    }
  }
  return {ok: false, error: 'MODEL_NOT_FOUND'};
}

function inspectSpreadsheetById(spreadsheetIdInput) {
  const id = extractSpreadsheetIdGs(spreadsheetIdInput);
  if (!id) {
    return {ok: false, error: 'INVALID_SPREADSHEET_ID'};
  }
  let targetSs;
  try {
    targetSs = openSpreadsheetByIdCached(id);
  } catch (err) {
    return {
      ok: false,
      error:
        'MODEL_SPREADSHEET_ACCESS_DENIED: ' +
        (err && err.message ? err.message : id),
    };
  }
  const sheetNames = targetSs.getSheets().map(function (sh) {
    return sh.getName();
  });
  const a1 = findSheetFlexible(targetSs, DEFAULT_A1_SHEET, [
    'master',
    'quycach',
  ]);
  const plan = findSheetFlexible(targetSs, DEFAULT_PLAN_SHEET, [
    'planship',
    'shippingplan',
    'shipment',
  ]);
  const pk = findSheetFlexible(targetSs, DEFAULT_PK_SHEET, [
    'checksheetpk',
    'checksheet',
    'packing',
  ]);
  return {
    ok: true,
    data: {
      spreadsheetId: id,
      spreadsheetName: targetSs.getName(),
      sheetNames: sheetNames,
      detected: {
        a1SheetName: a1 ? a1.getName() : '',
        planSheetName: plan ? plan.getName() : '',
        pkSheetName: pk ? pk.getName() : '',
      },
    },
  };
}

function normHeader(raw) {
  return String(raw == null ? '' : raw)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function findSheetFlexible(ss, targetName, fallbackPatterns) {
  if (!ss) return null;
  const exact = ss.getSheetByName(targetName);
  if (exact) return exact;

  const sheets = ss.getSheets();
  const targetNorm = normHeader(targetName);
  for (let i = 0; i < sheets.length; i++) {
    if (normHeader(sheets[i].getName()) === targetNorm) {
      return sheets[i];
    }
  }
  if (Array.isArray(fallbackPatterns)) {
    for (let p = 0; p < fallbackPatterns.length; p++) {
      const pat = fallbackPatterns[p];
      for (let i = 0; i < sheets.length; i++) {
        if (normHeader(sheets[i].getName()).indexOf(pat) !== -1) {
          return sheets[i];
        }
      }
    }
  }
  return null;
}

function toText(val) {
  if (val == null) return '';
  return String(val).trim();
}

function toNumber(val, fallback) {
  if (typeof val === 'number' && !isNaN(val)) return val;
  const s = String(val == null ? '' : val)
    .trim()
    .replace(/,/g, '')
    .replace(/\s+/g, '');
  if (!s) return fallback || 0;
  const n = Number(s);
  return isNaN(n) ? fallback || 0 : n;
}

function toIsoDate(val, tz) {
  if (val == null || val === '') return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz || 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  }
  if (typeof val === 'number' && val > 20000 && val < 80000) {
    // Excel serial number fallback
    const utcMs = Math.floor(val - 25569) * 86400 * 1000;
    const d = new Date(utcMs);
    if (!isNaN(d.getTime())) {
      return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
    }
  }
  const s = String(val).trim();
  const iso = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (iso) {
    return (
      iso[1] + '-' + ('0' + iso[2]).slice(-2) + '-' + ('0' + iso[3]).slice(-2)
    );
  }
  const dmy = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  if (dmy) {
    return (
      dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2)
    );
  }
  return s;
}

function getRegistrySpreadsheetId() {
  const cfg = getScriptConfig();
  const regId = extractSpreadsheetIdGs(cfg.registrySpreadsheetId);
  if (regId) return regId;
  if (cfg.spreadsheetId) return cfg.spreadsheetId;
  return '';
}

function readAppConfigMapById(ssId) {
  const cleanId = String(ssId || '').trim();
  if (!cleanId) return null;
  const cached = readCacheJson(CACHE_KEY_APP_CONFIG_PREFIX + cleanId);
  if (cached && typeof cached === 'object' && !Array.isArray(cached)) {
    return cached;
  }
  return null;
}

function resolveMappingFromAppConfigMap(regMap, mk) {
  if (!regMap || typeof regMap !== 'object') return null;
  const checkKeys = (keys, scope) => {
    for (let k = 0; k < keys.length; k++) {
      const wanted = keys[k];
      const entry = regMap[wanted];
      if (entry && entry.rawJson) {
        try {
          const parsed = JSON.parse(entry.rawJson);
          return {
            mapping: normalizeColumnMapping(parsed),
            source: 'sheet',
            scope: scope,
            configKey: wanted,
            updatedAt: entry.updatedAt || '',
          };
        } catch (err) {
          Logger.log('Invalid column mapping JSON in _AppConfig: ' + err);
        }
      }
    }
    return null;
  };
  if (mk) {
    const exact = checkKeys([MAPPING_CONFIG_KEY + ':' + mk], 'model');
    if (exact) return exact;
  }
  return checkKeys(
    [MAPPING_CONFIG_KEY + ':default', MAPPING_CONFIG_KEY],
    'default',
  );
}

function readColumnMappingFast(targetSs, modelKey) {
  const mk = cleanCellText(modelKey)
    .toUpperCase()
    .replace(/[^A-Z0-9_]+/g, '');
  const regId = getRegistrySpreadsheetId();
  if (regId) {
    const cachedRegMap = readAppConfigMapById(regId);
    if (cachedRegMap) {
      const hit = resolveMappingFromAppConfigMap(cachedRegMap, mk);
      if (hit) return hit;
    }
  }
  return readColumnMappingFromSheet(
    targetSs,
    modelKey,
    openRegistrySpreadsheet(),
  );
}

function readA1Sheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(Math.max(sheet.getLastColumn(), 17), 24);
  if (lastRow < 2) {
    return {rows: [], duplicates: [], headerRow: -1};
  }
  const grid = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  let headerIdx = -1;
  for (let i = 0; i < Math.min(grid.length, 10); i++) {
    const norms = grid[i].map(normHeader);
    if (
      norms.indexOf('sku') !== -1 &&
      (norms.indexOf('ct') !== -1 || norms.indexOf('model') !== -1)
    ) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx === -1) headerIdx = 1;

  const header = grid[headerIdx].map(normHeader);
  const colIdx = (cands, fallback) => {
    for (let k = 0; k < cands.length; k++) {
      const c = cands[k];
      for (let i = 0; i < header.length; i++) {
        if (header[i] === c || (header[i] && header[i].indexOf(c) !== -1)) {
          return i;
        }
      }
    }
    return fallback;
  };

  const cModel = colIdx(['model'], 1);
  const cSku = colIdx(['sku'], 2);
  const cCt = colIdx(['ct'], 3);
  const cBoxLayer = colIdx(['boxlayer'], 4);
  const cLayerPl = colIdx(['layerpallet', 'layerfullpl'], 5);
  const cBoxSize = colIdx(['boxsize'], 8);
  const cPalletSize = colIdx(['palletsize'], 10);
  const cEmptyBox = colIdx(['thungtrong'], 11);
  const cLid = colIdx(['nap'], 12);
  const cSleeve = colIdx(['quay'], 13);
  const cCornerTop1 = colIdx(['nepgoctren2'], 14);
  const cCornerTop2 = 15;
  const cCornerSide = colIdx(['nepgoccanh4'], 16);

  const rows = [];
  const duplicates = [];
  const seen = {};

  for (let r = headerIdx + 1; r < grid.length; r++) {
    const line = grid[r];
    if (!line) continue;
    const sku = toText(line[cSku]);
    if (!sku) continue;
    const key = sku.toUpperCase();
    if (seen[key]) {
      duplicates.push({sku: sku, rowNumber: r + 1});
      continue;
    }
    seen[key] = true;

    rows.push({
      sheetRowNumber: r + 1,
      tt: rows.length + 1,
      model: toText(line[cModel]),
      sku: sku,
      ct: toNumber(line[cCt], 0),
      boxPerLayer: toNumber(line[cBoxLayer], 0),
      layerPerPallet: toNumber(line[cLayerPl], 0),
      boxSize: toText(line[cBoxSize]),
      palletSize: toText(line[cPalletSize]),
      emptyBoxDim: toText(line[cEmptyBox]),
      lidDim: toText(line[cLid]),
      sleeveDim: toText(line[cSleeve]),
      cornerTop1Dim: toText(line[cCornerTop1]),
      cornerTop2Dim: toText(line[cCornerTop2]),
      cornerSideDim: toText(line[cCornerSide]),
    });
  }

  return {
    rows: rows,
    duplicates: duplicates,
    headerRow: headerIdx + 1,
  };
}

function detectPlanCols(headerRow) {
  const norms = headerRow.map(normHeader);
  const findCol = (patterns) => {
    for (let k = 0; k < patterns.length; k++) {
      const idx = norms.indexOf(patterns[k]);
      if (idx !== -1) return idx;
    }
    for (let k = 0; k < patterns.length; k++) {
      const p = patterns[k];
      for (let i = 0; i < norms.length; i++) {
        if (norms[i] && norms[i].indexOf(p) !== -1) return i;
      }
    }
    return -1;
  };

  return {
    shipDate: findCol([
      'shipdate',
      'pickupdate',
      'ngayship',
      'date',
      'etd',
      'deliverydate',
    ]),
    sku: findCol([
      'mahang',
      'gpn',
      'skuid',
      'sku',
      'partnumber',
      'partno',
      'material',
      'item',
      'pn',
    ]),
    qty: findCol([
      'qtysoluong',
      'shippingqty',
      'totalqty',
      'soluong',
      'quantity',
      'qty',
    ]),
    dn: findCol([
      'dn',
      'dncode',
      'dnno',
      'dnn',
      'deliverynote',
      'deliveryno',
      'sodon',
    ]),
    remark: findCol(['remark', 'ghichu', 'note', 'batch', 'lot']),
    country: findCol(['country', 'thitruong', 'market', 'destination', 'dest']),
    forwarder: findCol([
      'fowarder',
      'forwarder',
      'carrier',
      'fwdr',
      'nhavanchuyen',
    ]),
    ncuCu: findCol([
      'ncucu',
      'cuncu',
      'type',
      'producttype',
      'loaihang',
      'kindncu',
    ]),
  };
}

function readPlanShipSheet(sheet, tz, columnMapping) {
  const mapping = normalizeColumnMapping(
    columnMapping || DEFAULT_COLUMN_MAPPING,
  );
  const pd = mapping.planDest;
  const fallbackColIndices = {
    shipDate: colLetterToIndex(pd.shipDate) - 1,
    sku: colLetterToIndex(pd.sku) - 1,
    qty: colLetterToIndex(pd.qty) - 1,
    dn: colLetterToIndex(pd.dn) - 1,
    remark: colLetterToIndex(pd.remark) - 1,
    country: colLetterToIndex(pd.country) - 1,
    forwarder: colLetterToIndex(pd.forwarder) - 1,
    ncuCu: colLetterToIndex(pd.ncuCu) - 1,
  };
  const maxConfiguredCol = Math.max(
    22,
    fallbackColIndices.shipDate + 1,
    fallbackColIndices.sku + 1,
    fallbackColIndices.qty + 1,
    fallbackColIndices.dn + 1,
    fallbackColIndices.remark + 1,
    fallbackColIndices.country + 1,
    fallbackColIndices.forwarder + 1,
    fallbackColIndices.ncuCu + 1,
  );
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(
    Math.max(sheet.getLastColumn(), maxConfiguredCol),
    Math.max(maxConfiguredCol + 4, 30),
  );
  if (lastRow < 2) {
    return {rows: [], headerRow: -1};
  }
  const grid = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  let headerIdx = -1;
  let cols = null;
  let bestScore = 0;

  for (let i = 0; i < Math.min(grid.length, 15); i++) {
    const candidate = detectPlanCols(grid[i]);
    const score =
      (candidate.sku !== -1 ? 3 : 0) +
      (candidate.qty !== -1 ? 3 : 0) +
      (candidate.dn !== -1 ? 2 : 0) +
      (candidate.shipDate !== -1 ? 2 : 0) +
      (candidate.country !== -1 ? 1 : 0) +
      (candidate.forwarder !== -1 ? 1 : 0);
    if (score > bestScore && score >= 5) {
      bestScore = score;
      headerIdx = i;
      cols = candidate;
    }
  }

  if (headerIdx === -1 || !cols) {
    // Fallback hoàn toàn theo mapping cột trong _AppConfig
    headerIdx = Math.max(0, (pd.minDataRow || 3) - 2);
    cols = Object.assign({}, fallbackColIndices);
  } else {
    // Hỗ trợ ô tiêu đề gộp dọc 2 dòng (VD: V1:V2 chứa "NCU/CU" nằm ở dòng headerIdx - 1)
    if (cols.ncuCu === -1 && headerIdx > 0) {
      const aboveCols = detectPlanCols(grid[headerIdx - 1]);
      if (aboveCols.ncuCu !== -1) {
        cols.ncuCu = aboveCols.ncuCu;
      }
    }
    // Bổ sung fallback từ cấu hình _AppConfig nếu cột nào không tự khớp tên header
    const fKeys = [
      'shipDate',
      'sku',
      'qty',
      'dn',
      'remark',
      'country',
      'forwarder',
      'ncuCu',
    ];
    for (let k = 0; k < fKeys.length; k++) {
      const key = fKeys[k];
      if (
        cols[key] === -1 &&
        fallbackColIndices[key] >= 0 &&
        fallbackColIndices[key] < lastCol
      ) {
        cols[key] = fallbackColIndices[key];
      }
    }
  }

  const rows = [];
  for (let r = headerIdx + 1; r < grid.length; r++) {
    const line = grid[r];
    if (!line) continue;
    const sku = cols.sku !== -1 ? toText(line[cols.sku]) : '';
    const dn = cols.dn !== -1 ? toText(line[cols.dn]) : '';
    const qty = cols.qty !== -1 ? toNumber(line[cols.qty], 0) : 0;

    if (!sku && !dn && qty <= 0) continue;
    const skuNorm = normHeader(sku);
    if (skuNorm === 'total' || skuNorm === 'tong') continue;

    rows.push({
      sheetRowNumber: r + 1,
      shipDate: cols.shipDate !== -1 ? toIsoDate(line[cols.shipDate], tz) : '',
      sku: sku,
      qty: qty,
      dn: dn,
      remark: cols.remark !== -1 ? toText(line[cols.remark]) : '',
      country:
        cols.country !== -1 ? toText(line[cols.country]).toUpperCase() : '',
      forwarder: cols.forwarder !== -1 ? toText(line[cols.forwarder]) : '',
      ncuCu: cols.ncuCu !== -1 ? toText(line[cols.ncuCu]).toUpperCase() : '',
    });
  }

  return {
    rows: rows,
    headerRow: headerIdx + 1,
  };
}

function doGet(e) {
  return handleOpDoGet_(e);
}

function handleOpDoGet_(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!isAuthorized(params.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    const action = String(params.action || 'ping');

    if (action === 'listModels') {
      const registrySs = openRegistrySpreadsheet();
      if (!registrySs) {
        return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
      }
      return jsonResponse({
        ok: true,
        data: {
          registrySpreadsheetName: registrySs.getName(),
          models: readModelsFromRegistry(registrySs),
        },
      });
    }

    if (action === 'inspectSpreadsheet') {
      const inspected = inspectSpreadsheetById(params.spreadsheetId);
      if (!inspected.ok) {
        return jsonResponse({ok: false, error: inspected.error});
      }
      return jsonResponse({ok: true, data: inspected.data});
    }

    const ss = openTargetSpreadsheet(params.spreadsheetId);
    if (!ss) {
      return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
    }
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const a1TargetName = String(params.a1Sheet || DEFAULT_A1_SHEET).trim();
    const planTargetName = String(
      params.planSheet || DEFAULT_PLAN_SHEET,
    ).trim();

    const mappingInfo = readColumnMappingFast(ss, params.modelKey);

    if (action === 'getColumnMapping') {
      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          columnMapping: mappingInfo.mapping,
          columnMappingMeta: {
            source: mappingInfo.source,
            updatedAt: mappingInfo.updatedAt,
            sheetName: CONFIG_SHEET_NAME,
          },
        },
      });
    }

    if (action === 'ping') {
      const a1Sheet = findSheetFlexible(ss, a1TargetName, [
        'master',
        'quycach',
      ]);
      const planSheet = findSheetFlexible(ss, planTargetName, [
        'planship',
        'shippingplan',
        'shipment',
      ]);
      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          spreadsheetId: ss.getId(),
          timeZone: tz,
          serverTime: new Date().toISOString(),
          sheets: ss.getSheets().map(function (s) {
            return s.getName();
          }),
          a1SheetFound: a1Sheet ? a1Sheet.getName() : '',
          planSheetFound: planSheet ? planSheet.getName() : '',
          a1LastRow: a1Sheet ? a1Sheet.getLastRow() : 0,
          planLastRow: planSheet ? planSheet.getLastRow() : 0,
          columnMapping: mappingInfo.mapping,
          columnMappingMeta: {
            source: mappingInfo.source,
            updatedAt: mappingInfo.updatedAt,
            sheetName: CONFIG_SHEET_NAME,
          },
        },
      });
    }

    if (action === 'load') {
      const wantA1 = params.wantA1 !== '0';
      const wantPlan = params.wantPlan !== '0';
      const result = {
        spreadsheetName: ss.getName(),
        timeZone: tz,
        serverTime: new Date().toISOString(),
        a1SheetName: '',
        planSheetName: '',
        a1Rows: null,
        a1Duplicates: [],
        planRows: null,
        columnMapping: mappingInfo.mapping,
        columnMappingMeta: {
          source: mappingInfo.source,
          updatedAt: mappingInfo.updatedAt,
          sheetName: CONFIG_SHEET_NAME,
        },
      };

      if (wantA1) {
        const a1Sheet = findSheetFlexible(ss, a1TargetName, [
          'master',
          'quycach',
        ]);
        if (!a1Sheet) {
          return jsonResponse({
            ok: false,
            error: 'A1_SHEET_NOT_FOUND: ' + a1TargetName,
          });
        }
        const a1Data = readA1Sheet(a1Sheet);
        result.a1SheetName = a1Sheet.getName();
        result.a1Rows = a1Data.rows;
        result.a1Duplicates = a1Data.duplicates;
      }

      if (wantPlan) {
        const planSheet = findSheetFlexible(ss, planTargetName, [
          'planship',
          'shippingplan',
          'shipment',
        ]);
        if (!planSheet) {
          return jsonResponse({
            ok: false,
            error: 'PLAN_SHEET_NOT_FOUND: ' + planTargetName,
          });
        }
        const planData = readPlanShipSheet(planSheet, tz, mappingInfo.mapping);
        result.planSheetName = planSheet.getName();
        result.planRows = planData.rows;
      }

      return jsonResponse({ok: true, data: result});
    }

    return jsonResponse({ok: false, error: 'UNKNOWN_GET_ACTION'});
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err),
    });
  }
}

/**
 * Chuyển chuỗi ngày ISO yyyy-mm-dd thành Date object tại 00:00 theo múi giờ spreadsheet
 * để công thức WEEKNUM(D, 2) và SUMIFS hoạt động đúng chuẩn.
 */
function parseIsoDateForSheet(iso) {
  const s = String(iso || '').trim();
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return s;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
}

/**
 * Trim khoảng trắng 2 đầu (kể cả \u00A0, tab, newline) và gom khoảng trắng thừa.
 */
function cleanCellText(val) {
  return String(val == null ? '' : val)
    .replace(/[\u00A0\t\r\n]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/**
 * Kiểm tra ô có dữ liệu thực sự hay không (bỏ qua chuỗi rỗng, chỉ chứa space/\u00A0, công thức trả về "").
 */
function hasMeaningfulValue(v) {
  if (v === null || v === undefined || v === '') return false;
  if (typeof v === 'number') return !isNaN(v);
  if (v instanceof Date) return !isNaN(v.getTime());
  return String(v).replace(/[\s\u00A0]+/g, '') !== '';
}

/**
 * Chuẩn hóa DN: nếu toàn chữ số thì lưu dạng số (khớp với DN gốc trong Plan ship & Check sheet PK)
 */
function normalizeDnValue(raw) {
  const s = cleanCellText(raw);
  if (!s) return '';
  if (/^\d+$/.test(s)) return Number(s);
  return s;
}

/**
 * Tìm dòng dữ liệu thực sự cuối cùng dựa trên các cột chỉ định (bỏ qua dòng chỉ có công thức trống
 * hoặc ô chỉ chứa khoảng trắng thừa), đảm bảo dòng đang có dữ liệu tới 440 -> luôn trả 440 -> ghi dòng 441.
 */
function detectPkInputCols(pkSheet, pkMinRow, fallbackDn, fallbackQty) {
  let colDn = fallbackDn;
  let colQty = fallbackQty;
  try {
    const scanRows = Math.min(Math.max(1, pkMinRow - 1), 10);
    const maxCol = Math.min(Math.max(pkSheet.getLastColumn(), 18), 30);
    const grid = pkSheet.getRange(1, 1, scanRows, maxCol).getValues();
    let detectedDn = 0;
    let detectedQty = 0;
    const qtyExcludeRe =
      /(trong|cohang|tong|cannang|carton|checklai|empty|filled|total|weight|ifuse)/;

    for (let r = grid.length - 1; r >= 0; r--) {
      const row = grid[r] || [];
      for (let c = 0; c < row.length; c++) {
        const nh = normHeader(row[c]);
        if (!nh) continue;
        if (
          !detectedDn &&
          (nh === 'dn' || nh === 'dnno' || nh === 'dnnumber')
        ) {
          detectedDn = c + 1;
        }
        if (
          !detectedQty &&
          !qtyExcludeRe.test(nh) &&
          (nh === 'soluongpallet' ||
            nh === 'slpallet' ||
            nh === 'palletqty' ||
            nh === 'qtypallet' ||
            nh === 'soluong' ||
            nh.indexOf('soluongpallet') !== -1 ||
            nh.indexOf('slpallet') !== -1 ||
            nh.indexOf('palletqty') !== -1)
        ) {
          detectedQty = c + 1;
        }
      }
      if (detectedDn && detectedQty) break;
    }
    if (detectedDn >= 1) colDn = detectedDn;
    if (detectedQty >= 1) colQty = detectedQty;
  } catch (err) {
    // Fallback cleanly to configured _AppConfig columns
  }
  return {colDn: colDn, colQty: colQty};
}

function findLastDataRowByCols(sheet, cols, minDataRow, options) {
  const ignoreZero = Boolean(options && options.ignoreZero);
  const maxRow = sheet.getLastRow();
  if (maxRow < minDataRow) return minDataRow - 1;
  const maxCol = Math.max.apply(null, cols);
  const values = sheet
    .getRange(minDataRow, 1, maxRow - minDataRow + 1, maxCol)
    .getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    for (let k = 0; k < cols.length; k++) {
      const v = row[cols[k] - 1];
      if (ignoreZero && typeof v === 'number' && v === 0) continue;
      if (hasMeaningfulValue(v)) {
        return minDataRow + i;
      }
    }
  }
  return minDataRow - 1;
}

/**
 * Copy công thức (PASTE_FORMULA) từ templateRow xuống các dòng [startRow .. endRow]
 * cho các dải cột công thức (VD: [[1,3],[5,7],[14,21]]).
 * Nếu ô ở templateRow bị mất công thức (vd: bị dán giá trị cứng), tự lùi ngược lên
 * tới minTemplateRow để tìm dòng gần nhất còn công thức.
 * CHỈ copy vào những ô đang chưa có công thức để giữ nguyên toàn bộ công thức sẵn có!
 */
function ensureFormulasInRanges(
  sheet,
  templateRow,
  startRow,
  count,
  ranges,
  minTemplateRow,
) {
  if (count <= 0 || templateRow < 1) return;
  const minRow = minTemplateRow && minTemplateRow >= 1 ? minTemplateRow : 1;

  for (let rIdx = 0; rIdx < ranges.length; rIdx++) {
    const startCol = ranges[rIdx][0];
    const endCol = ranges[rIdx][1];
    const numCols = endCol - startCol + 1;

    const templateFormulas = sheet
      .getRange(templateRow, startCol, 1, numCols)
      .getFormulas()[0];
    const existingFormulas = sheet
      .getRange(startRow, startCol, count, numCols)
      .getFormulas();

    for (let c = 0; c < numCols; c++) {
      let missingCount = 0;
      for (let i = 0; i < count; i++) {
        if (!existingFormulas[i][c]) missingCount++;
      }
      if (missingCount === 0) continue;

      const col = startCol + c;
      let srcRow = templateFormulas[c] ? templateRow : 0;

      // Nếu dòng mẫu cuối cùng bị mất công thức (giá trị cứng), tìm ngược lên dòng gần nhất có công thức
      if (!srcRow && templateRow > minRow) {
        const searchRows = templateRow - minRow;
        const aboveFormulas = sheet
          .getRange(minRow, col, searchRows, 1)
          .getFormulas();
        for (let r = aboveFormulas.length - 1; r >= 0; r--) {
          if (aboveFormulas[r][0]) {
            srcRow = minRow + r;
            break;
          }
        }
      }
      if (!srcRow) continue;

      const src = sheet.getRange(srcRow, col, 1, 1);
      let srcFmt = '';
      try {
        if (typeof src.getNumberFormat === 'function') {
          const fmt = String(src.getNumberFormat() || '').trim();
          if (fmt && fmt !== 'General' && fmt !== '@') srcFmt = fmt;
        }
      } catch (fmtErr) {
        srcFmt = '';
      }
      if (missingCount === count) {
        const dstRange = sheet.getRange(startRow, col, count, 1);
        src.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        if (srcFmt && typeof dstRange.setNumberFormat === 'function') {
          dstRange.setNumberFormat(srcFmt);
        }
      } else {
        for (let i = 0; i < count; i++) {
          if (!existingFormulas[i][c]) {
            const dstCell = sheet.getRange(startRow + i, col, 1, 1);
            src.copyTo(
              dstCell,
              SpreadsheetApp.CopyPasteType.PASTE_FORMULA,
              false,
            );
            if (srcFmt && typeof dstCell.setNumberFormat === 'function') {
              dstCell.setNumberFormat(srcFmt);
            }
          }
        }
      }
    }
  }
}

function doPost(e) {
  return handleOpDoPost_(e);
}

function handleOpDoPost_(e) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    const rawBody =
      e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);

    if (!isAuthorized(body.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    if (!lock.tryLock(30000)) {
      return jsonResponse({ok: false, error: 'LOCK_BUSY'});
    }
    lockAcquired = true;

    // Ép đồng bộ trạng thái mới nhất sau người trước vừa nhả lock (tránh 2-3 người ghi đè dòng nhau)
    SpreadsheetApp.flush();

    const action = String(body.action || '');

    if (action === 'upsertModel') {
      const adminAuth = verifyAdminJwt(body.authToken);
      if (!adminAuth.ok) {
        return jsonResponse({ok: false, error: adminAuth.error});
      }
      const registrySs = openRegistrySpreadsheet();
      if (!registrySs) {
        return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
      }
      const savedModel = upsertModelInRegistry(registrySs, body);
      if (!savedModel.ok) {
        return jsonResponse({ok: false, error: savedModel.error});
      }
      return jsonResponse({ok: true, data: savedModel});
    }

    if (action === 'setModelStatus') {
      const adminAuth = verifyAdminJwt(body.authToken);
      if (!adminAuth.ok) {
        return jsonResponse({ok: false, error: adminAuth.error});
      }
      const registrySs = openRegistrySpreadsheet();
      if (!registrySs) {
        return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
      }
      const statusRes = setModelStatusInRegistry(
        registrySs,
        body.modelKey,
        body.status,
      );
      if (!statusRes.ok) {
        return jsonResponse({ok: false, error: statusRes.error});
      }
      return jsonResponse({ok: true, data: statusRes});
    }

    const ss = openTargetSpreadsheet(body.spreadsheetId);
    if (!ss) {
      return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
    }

    if (action === 'saveColumnMapping') {
      // Cho phép cả user thường / chưa đăng nhập tùy chỉnh mapping cột khi làm Order Packing từ file DC.
      // Lưu tập trung tại _AppConfig của DB chung (theo key từng modelKey) để không tạo tab rác ở file model!
      const registrySs = openRegistrySpreadsheet();
      const saved = saveColumnMappingToSheet(
        ss,
        body.columnMapping,
        body.modelKey,
        registrySs,
      );
      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          columnMapping: saved.mapping,
          columnMappingMeta: {
            source: saved.source,
            scope: saved.scope,
            configKey: saved.configKey,
            updatedAt: saved.updatedAt,
            sheetName: CONFIG_SHEET_NAME,
          },
        },
      });
    }

    if (action === 'appendOrderPacking') {
      // Cho phép user thường / chưa đăng nhập tạo Order Packing từ file DC ('dcImport').
      // Thêm dòng thủ công ('manual' hoặc thiếu source) bắt buộc JWT admin hợp lệ!
      const appendSource = String(body.source || 'manual').trim();
      if (appendSource !== 'dcImport') {
        const adminAuth = verifyAdminJwt(body.authToken);
        if (!adminAuth.ok) {
          return jsonResponse({ok: false, error: adminAuth.error});
        }
      }

      const storedMappingInfo = readColumnMappingFromSheet(
        ss,
        body.modelKey,
        openRegistrySpreadsheet(),
      );
      const activeMapping = body.columnMapping
        ? normalizeColumnMapping(body.columnMapping)
        : storedMappingInfo.mapping;
      const planDest = activeMapping.planDest;
      const pkDest = activeMapping.pkDest;

      const planSheetName = String(
        body.planSheetName || DEFAULT_PLAN_SHEET,
      ).trim();
      const pkSheetName = String(
        body.pkSheetName || pkDest.sheetName || DEFAULT_PK_SHEET,
      ).trim();
      const rawPlanRows = Array.isArray(body.planRows) ? body.planRows : [];
      const pkRows = Array.isArray(body.pkRows) ? body.pkRows : [];

      // Trim & validate lại toàn bộ dữ liệu phía server (bảo vệ 2 lớp)
      const planRows = [];
      const formulaDangerRe = /^[=+\-@]/;
      for (let i = 0; i < rawPlanRows.length; i++) {
        const r = rawPlanRows[i] || {};
        const sku = cleanCellText(r.sku);
        const dnVal = cleanCellText(r.dn);
        const remarkVal = cleanCellText(r.remark);
        const countryVal = cleanCellText(r.country).toUpperCase();
        const forwarderVal = cleanCellText(r.forwarder);
        const ncuCuVal = cleanCellText(r.ncuCu).toUpperCase();
        const qty = Number(
          String(r.qty == null ? '' : r.qty).replace(/[\s\u00A0,]+/g, ''),
        );
        if (!sku || formulaDangerRe.test(sku) || !isFinite(qty) || qty <= 0) {
          return jsonResponse({
            ok: false,
            error:
              'INVALID_ROW_DATA: Dòng ' +
              (i + 1) +
              ' thiếu SKU hoặc số lượng không hợp lệ.',
          });
        }
        if (
          formulaDangerRe.test(dnVal) ||
          formulaDangerRe.test(remarkVal) ||
          formulaDangerRe.test(countryVal) ||
          formulaDangerRe.test(forwarderVal) ||
          formulaDangerRe.test(ncuCuVal)
        ) {
          return jsonResponse({
            ok: false,
            error:
              'INVALID_ROW_DATA: Dòng ' +
              (i + 1) +
              ' chứa ký tự công thức không hợp lệ (=, +, -, @).',
          });
        }
        planRows.push({
          shipDate: cleanCellText(r.shipDate),
          sku: sku,
          qty: qty,
          dn: dnVal,
          remark: remarkVal,
          country: countryVal,
          forwarder: forwarderVal,
          ncuCu: ncuCuVal,
        });
      }

      if (planRows.length === 0 && pkRows.length === 0) {
        return jsonResponse({ok: false, error: 'NO_ROWS_TO_APPEND'});
      }

      const planSheet = findSheetFlexible(ss, planSheetName, [
        'planship',
        'shippingplan',
        'shipment',
      ]);
      if (!planSheet) {
        return jsonResponse({
          ok: false,
          error: 'PLAN_SHEET_NOT_FOUND: ' + planSheetName,
        });
      }

      const pkSheet = findSheetFlexible(ss, pkSheetName, [
        'checksheetpk',
        'checksheet',
        'packing',
      ]);

      // 1. Ghi tiếp vào các cột input của sheet Plan ship theo cấu hình động trong _AppConfig
      let planStartRow = 0;
      let planAppended = 0;
      if (planRows.length > 0) {
        const planMinRow = Math.max(2, parseInt(planDest.minDataRow, 10) || 3);
        const colShipDate = colLetterToIndex(planDest.shipDate);
        const colSku = colLetterToIndex(planDest.sku);
        const colQty = colLetterToIndex(planDest.qty);
        const colDn = colLetterToIndex(planDest.dn);
        const colRemark = colLetterToIndex(planDest.remark);
        const colCountry = colLetterToIndex(planDest.country);
        const colForwarder = colLetterToIndex(planDest.forwarder);
        const colNcuCu = colLetterToIndex(planDest.ncuCu);

        const planInputCols = [
          colShipDate,
          colSku,
          colQty,
          colDn,
          colRemark,
          colCountry,
          colForwarder,
          colNcuCu,
        ].filter(function (c) {
          return c >= 1;
        });
        const keyCols = [colSku, colQty, colDn].filter(function (c) {
          return c >= 1;
        });
        const lastPlanData = findLastDataRowByCols(
          planSheet,
          keyCols.length ? keyCols : [8, 9, 10],
          planMinRow,
        );
        const templatePlanRow =
          lastPlanData >= planMinRow ? lastPlanData : planMinRow;
        planStartRow = lastPlanData + 1;
        planAppended = planRows.length;

        if (colShipDate >= 1) {
          const dVals = planRows.map(function (r) {
            return [parseIsoDateForSheet(r.shipDate)];
          });
          const dRange = planSheet.getRange(
            planStartRow,
            colShipDate,
            planAppended,
            1,
          );
          dRange.setValues(dVals);
          dRange.setNumberFormat('mm/dd/yyyy');
        }
        if (colSku >= 1) {
          planSheet.getRange(planStartRow, colSku, planAppended, 1).setValues(
            planRows.map(function (r) {
              return [cleanCellText(r.sku)];
            }),
          );
        }
        if (colQty >= 1) {
          planSheet.getRange(planStartRow, colQty, planAppended, 1).setValues(
            planRows.map(function (r) {
              return [Number(r.qty) || 0];
            }),
          );
        }
        if (colDn >= 1) {
          planSheet.getRange(planStartRow, colDn, planAppended, 1).setValues(
            planRows.map(function (r) {
              return [normalizeDnValue(r.dn)];
            }),
          );
        }
        if (colRemark >= 1) {
          planSheet
            .getRange(planStartRow, colRemark, planAppended, 1)
            .setValues(
              planRows.map(function (r) {
                return [cleanCellText(r.remark)];
              }),
            );
        }
        if (colCountry >= 1) {
          planSheet
            .getRange(planStartRow, colCountry, planAppended, 1)
            .setValues(
              planRows.map(function (r) {
                return [cleanCellText(r.country).toUpperCase()];
              }),
            );
        }
        if (colForwarder >= 1) {
          planSheet
            .getRange(planStartRow, colForwarder, planAppended, 1)
            .setValues(
              planRows.map(function (r) {
                return [cleanCellText(r.forwarder)];
              }),
            );
        }
        if (colNcuCu >= 1) {
          planSheet.getRange(planStartRow, colNcuCu, planAppended, 1).setValues(
            planRows.map(function (r) {
              return [cleanCellText(r.ncuCu).toUpperCase()];
            }),
          );
        }

        // Tự động xác định toàn bộ các cột còn lại (ngoài cột input) để kéo công thức xuống
        const maxPlanCol = Math.max(
          planSheet.getLastColumn(),
          Math.max.apply(null, planInputCols),
        );
        const planFormulaRanges = buildFormulaRangesExcludingCols(
          maxPlanCol,
          planInputCols,
        );
        ensureFormulasInRanges(
          planSheet,
          templatePlanRow,
          planStartRow,
          planAppended,
          planFormulaRanges,
          planMinRow,
        );

        // Fallback an toàn cho cột E (SKU ID) nếu layout gốc (SKU ở cột H = 8)
        if (colSku === 8 && planInputCols.indexOf(5) === -1) {
          const eRange = planSheet.getRange(planStartRow, 5, planAppended, 1);
          const eFormulas = eRange.getFormulas();
          const eValues = eRange.getValues();
          for (let i = 0; i < planAppended; i++) {
            if (
              !eFormulas[i][0] &&
              (eValues[i][0] === '' || eValues[i][0] === null)
            ) {
              planSheet
                .getRange(planStartRow + i, 5, 1, 1)
                .setFormula('=H' + (planStartRow + i));
            }
          }
        }
      }

      // 2. Ghi tiếp các dòng pallet đã chia vào Check sheet PK (tự nhận diện cột DN & Số lượng Pallet theo header thực tế của từng model!)
      let pkStartRow = 0;
      let pkAppended = 0;
      if (pkSheet && pkRows.length > 0) {
        const pkMinRow = Math.max(2, parseInt(pkDest.minDataRow, 10) || 6);
        const pkColsDetected = detectPkInputCols(
          pkSheet,
          pkMinRow,
          colLetterToIndex(pkDest.dn),
          colLetterToIndex(pkDest.palletQty),
        );
        const colPkDn = pkColsDetected.colDn;
        const colPkQty = pkColsDetected.colQty;
        const pkInputCols = [colPkDn, colPkQty].filter(function (c) {
          return c >= 1;
        });

        // Ưu tiên tìm dòng cuối có DN thực sự để KHÔNG bị nhảy qua hàng trăm dòng công thức rỗng trả 0 / #N/A!
        const pkKeyCols =
          colPkDn >= 1 ? [colPkDn] : pkInputCols.length ? pkInputCols : [8, 15];
        const lastPkData = findLastDataRowByCols(pkSheet, pkKeyCols, pkMinRow, {
          ignoreZero: true,
        });
        const templatePkRow = lastPkData >= pkMinRow ? lastPkData : pkMinRow;
        pkStartRow = lastPkData + 1;
        pkAppended = pkRows.length;

        if (colPkDn >= 1) {
          pkSheet.getRange(pkStartRow, colPkDn, pkAppended, 1).setValues(
            pkRows.map(function (r) {
              return [normalizeDnValue(r.dn)];
            }),
          );
        }
        if (colPkQty >= 1) {
          pkSheet.getRange(pkStartRow, colPkQty, pkAppended, 1).setValues(
            pkRows.map(function (r) {
              return [Number(r.palletQty) || 0];
            }),
          );
        }

        // Tự động kéo công thức cho tất cả các cột còn lại (ngoài DN và SL Pallet)
        const maxPkCol = Math.max(
          pkSheet.getLastColumn(),
          Math.max.apply(null, pkInputCols),
          18,
        );
        const pkFormulaRanges = buildFormulaRangesExcludingCols(
          maxPkCol,
          pkInputCols,
        );
        ensureFormulasInRanges(
          pkSheet,
          templatePkRow,
          pkStartRow,
          pkAppended,
          pkFormulaRanges,
          pkMinRow,
        );

        // Tô màu pastel phân nhóm cho các SKU + DN có nhiều pallet (cột E:R)
        applyMultiPalletColors(pkSheet, pkStartRow, pkRows, lastPkData);
      }

      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          planSheetName: planSheet.getName(),
          planStartRow: planStartRow,
          planAppended: planAppended,
          pkSheetFound: Boolean(pkSheet),
          pkSheetName: pkSheet ? pkSheet.getName() : '',
          pkStartRow: pkStartRow,
          pkAppended: pkAppended,
          serverTime: new Date().toISOString(),
        },
      });
    }

    if (action === 'updateOrderPackingRow') {
      const adminAuth = verifyAdminJwt(body.authToken);
      if (!adminAuth.ok) {
        return jsonResponse({ok: false, error: adminAuth.error});
      }

      const storedMappingInfo = readColumnMappingFromSheet(
        ss,
        body.modelKey,
        openRegistrySpreadsheet(),
      );
      const activeMapping = body.columnMapping
        ? normalizeColumnMapping(body.columnMapping)
        : storedMappingInfo.mapping;
      const planDest = activeMapping.planDest;
      const pkDest = activeMapping.pkDest;

      const planSheetName = String(
        body.planSheetName || DEFAULT_PLAN_SHEET,
      ).trim();
      const pkSheetName = String(
        body.pkSheetName || pkDest.sheetName || DEFAULT_PK_SHEET,
      ).trim();
      const planSheet = findSheetFlexible(ss, planSheetName, [
        'planship',
        'shippingplan',
        'shipment',
      ]);
      if (!planSheet) {
        return jsonResponse({
          ok: false,
          error: 'PLAN_SHEET_NOT_FOUND: ' + planSheetName,
        });
      }

      const pkSheet = findSheetFlexible(ss, pkSheetName, [
        'checksheetpk',
        'checksheet',
        'packing',
      ]);

      const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
      const originalMatch = body.originalMatch || {};
      const rawNext = body.updatedRow || {};
      const newPkRows = Array.isArray(body.pkRows) ? body.pkRows : [];

      const nextSku = cleanCellText(rawNext.sku).toUpperCase();
      const nextQty = Number(
        String(rawNext.qty == null ? '' : rawNext.qty).replace(
          /[\s\u00A0,]+/g,
          '',
        ),
      );
      if (
        !nextSku ||
        /^[=+\-@]/.test(nextSku) ||
        !isFinite(nextQty) ||
        nextQty <= 0 ||
        Math.floor(nextQty) !== nextQty
      ) {
        return jsonResponse({
          ok: false,
          error:
            'INVALID_ROW_DATA: Mã hàng (SKU) hoặc số lượng phải là số nguyên dương hợp lệ.',
        });
      }

      const nextRowClean = {
        shipDate: cleanCellText(rawNext.shipDate),
        sku: nextSku,
        qty: nextQty,
        dn: cleanCellText(rawNext.dn),
        remark: cleanCellText(rawNext.remark),
        country: cleanCellText(rawNext.country).toUpperCase(),
        forwarder: cleanCellText(rawNext.forwarder),
        ncuCu: cleanCellText(rawNext.ncuCu).toUpperCase(),
      };

      const planMinRow = Math.max(2, parseInt(planDest.minDataRow, 10) || 3);
      const pCols = {
        shipDate: colLetterToIndex(planDest.shipDate),
        sku: colLetterToIndex(planDest.sku),
        qty: colLetterToIndex(planDest.qty),
        dn: colLetterToIndex(planDest.dn),
        remark: colLetterToIndex(planDest.remark),
        country: colLetterToIndex(planDest.country),
        forwarder: colLetterToIndex(planDest.forwarder),
        ncuCu: colLetterToIndex(planDest.ncuCu),
      };

      const targetPlanRow = findPlanRowForUpdate(
        planSheet,
        pCols,
        planMinRow,
        originalMatch,
        tz,
      );
      if (targetPlanRow === -1) {
        return jsonResponse({
          ok: false,
          error: 'ROW_NOT_FOUND',
        });
      }

      // Đọc toàn bộ dòng Plan ship trong 1 lần RPC duy nhất (thay vì 8 lần getValue() lẻ)
      const planMaxCol = Math.max(
        pCols.shipDate,
        pCols.sku,
        pCols.qty,
        pCols.dn,
        pCols.remark,
        pCols.country,
        pCols.forwarder,
        pCols.ncuCu,
        1,
      );
      const rawPlanRow = planSheet
        .getRange(targetPlanRow, 1, 1, planMaxCol)
        .getValues()[0];
      const readPlanCell = function (col) {
        return col >= 1 ? rawPlanRow[col - 1] : '';
      };
      const currentRowOnSheet = {
        shipDate:
          pCols.shipDate >= 1
            ? toIsoDate(readPlanCell(pCols.shipDate), tz)
            : '',
        sku:
          pCols.sku >= 1
            ? cleanCellText(readPlanCell(pCols.sku)).toUpperCase()
            : '',
        qty: pCols.qty >= 1 ? toNumber(readPlanCell(pCols.qty), 0) : 0,
        dn: pCols.dn >= 1 ? cleanCellText(readPlanCell(pCols.dn)) : '',
        remark:
          pCols.remark >= 1 ? cleanCellText(readPlanCell(pCols.remark)) : '',
        country:
          pCols.country >= 1
            ? cleanCellText(readPlanCell(pCols.country)).toUpperCase()
            : '',
        forwarder:
          pCols.forwarder >= 1
            ? cleanCellText(readPlanCell(pCols.forwarder))
            : '',
        ncuCu:
          pCols.ncuCu >= 1
            ? cleanCellText(readPlanCell(pCols.ncuCu)).toUpperCase()
            : '',
      };

      const changeParts = buildEditChangePartsGs(
        currentRowOnSheet,
        nextRowClean,
      );
      // Optimistic Concurrency Check: nếu caller gửi snapshot lúc mở modal và không bật forceOverwrite,
      // kiểm tra xem dòng này trên Google Sheets có vừa bị người khác sửa trước đó không.
      if (!body.forceOverwrite && originalMatch && originalMatch.expected) {
        const planConflict = detectPlanRowConflict(
          currentRowOnSheet,
          originalMatch.expected,
          targetPlanRow,
        );
        if (planConflict) {
          return jsonResponse({
            ok: false,
            error: 'ROW_CONFLICT',
            conflict: planConflict,
          });
        }
      }

      const mergedRemark = mergeRemarkForEditGs(
        currentRowOnSheet.remark,
        nextRowClean.remark,
        changeParts,
        500,
      );

      // Gom các cột input liền kề thành ít lần setValues() nhất (tuyệt đối không chạm cột công thức!)
      const planWriteMap = {};
      if (pCols.shipDate >= 1 && nextRowClean.shipDate) {
        planWriteMap[pCols.shipDate] = parseIsoDateForSheet(
          nextRowClean.shipDate,
        );
      }
      if (pCols.sku >= 1) planWriteMap[pCols.sku] = nextRowClean.sku;
      if (pCols.qty >= 1) planWriteMap[pCols.qty] = nextRowClean.qty;
      if (pCols.dn >= 1)
        planWriteMap[pCols.dn] = normalizeDnValue(nextRowClean.dn);
      if (pCols.remark >= 1) planWriteMap[pCols.remark] = mergedRemark;
      if (pCols.country >= 1)
        planWriteMap[pCols.country] = nextRowClean.country;
      if (pCols.forwarder >= 1)
        planWriteMap[pCols.forwarder] = nextRowClean.forwarder;
      if (pCols.ncuCu >= 1) planWriteMap[pCols.ncuCu] = nextRowClean.ncuCu;
      writeContiguousCells(planSheet, targetPlanRow, planWriteMap);
      if (
        pCols.shipDate >= 1 &&
        nextRowClean.shipDate &&
        nextRowClean.shipDate !== currentRowOnSheet.shipDate
      ) {
        planSheet
          .getRange(targetPlanRow, pCols.shipDate, 1, 1)
          .setNumberFormat('mm/dd/yyyy');
      }

      // Đồng bộ & chia lại pallet tại chỗ trên Check sheet PK (hỗ trợ ĐẦU / GIỮA / CUỐI / RỜI RẠC!)
      let pkResult = {
        synced: false,
        reason: 'NO_PK_SHEET',
        action: 'none',
        inserted: 0,
        deleted: 0,
        finalIndices: [],
      };
      if (pkSheet) {
        const pkMinRow = Math.max(2, parseInt(pkDest.minDataRow, 10) || 6);
        const pkColsDetected = detectPkInputCols(
          pkSheet,
          pkMinRow,
          colLetterToIndex(pkDest.dn),
          colLetterToIndex(pkDest.palletQty),
        );
        const colPkDn = pkColsDetected.colDn;
        const colPkQty = pkColsDetected.colQty;
        // Detect cột SKU trên Check sheet PK (mặc định G = 7) để lọc chính xác khi 1 DN có nhiều SKU
        let colPkSku = 7;
        const pkHeaderRowIdx = Math.max(1, pkMinRow - 1);
        const pkHeaderVals = pkSheet
          .getRange(
            pkHeaderRowIdx,
            1,
            1,
            Math.min(Math.max(pkSheet.getLastColumn(), 18), 30),
          )
          .getValues()[0];
        for (let h = 0; h < pkHeaderVals.length; h++) {
          const nh = normHeader(pkHeaderVals[h]);
          if (
            nh === 'mahang' ||
            nh === 'sku' ||
            nh === 'skuid' ||
            nh === 'gpn'
          ) {
            colPkSku = h + 1;
            break;
          }
        }

        const oldDnForPk = currentRowOnSheet.dn || originalMatch.dn;
        const oldSkuForPk = currentRowOnSheet.sku || originalMatch.sku;
        if (!oldDnForPk && !nextRowClean.dn) {
          pkResult = {
            synced: false,
            reason: 'MISSING_DN',
            action: 'none',
            inserted: 0,
            deleted: 0,
            finalIndices: [],
          };
        } else {
          const dupPlanCount = oldDnForPk
            ? countPlanRowsBySkuDn(
                planSheet,
                pCols,
                planMinRow,
                oldSkuForPk,
                oldDnForPk,
              )
            : 0;
          const oldIndices = oldDnForPk
            ? findPkRowIndicesForTarget(
                pkSheet,
                colPkDn,
                colPkSku,
                pkMinRow,
                oldDnForPk,
                oldSkuForPk,
              )
            : [];

          // Bảo vệ dữ liệu thật (VD: PKK4 GA10868-US|86760320, 4CS4 GA11581-US|86764017):
          // nếu Plan ship có >= 2 dòng trùng cùng (SKU + DN), KHÔNG được xóa/ghi đè toàn bộ dòng anh em trên Check sheet PK!
          let safeIndices = oldIndices;
          let ambiguousDuplicate = false;
          if (dupPlanCount > 1 && oldIndices.length > 0) {
            const matchedSingle = pickUniquePkRowByQty(
              pkSheet,
              oldIndices,
              colPkQty,
              currentRowOnSheet.qty,
            );
            if (matchedSingle.length === 1) {
              safeIndices = matchedSingle;
            } else {
              ambiguousDuplicate = true;
            }
          }

          if (ambiguousDuplicate) {
            pkResult = {
              synced: false,
              reason: 'AMBIGUOUS_DUPLICATE_SKU_DN',
              duplicateCount: dupPlanCount,
              action: 'skipped',
              inserted: 0,
              deleted: 0,
              finalIndices: oldIndices,
            };
          } else {
            const normalizedPkRows = newPkRows.map(function (p) {
              return {
                sku: nextRowClean.sku,
                dn: p.dn || nextRowClean.dn,
                palletQty: Number(p.palletQty) || 0,
              };
            });
            const resSync = syncPkRowsInPlace(
              pkSheet,
              safeIndices,
              normalizedPkRows,
              colPkDn,
              colPkQty,
              pkMinRow,
            );
            pkResult = {
              synced: true,
              reason: '',
              action: resSync.action,
              inserted: resSync.inserted,
              deleted: resSync.deleted,
              finalIndices: resSync.finalIndices,
            };
          }
        }
      }

      return jsonResponse({
        ok: true,
        data: {
          spreadsheetName: ss.getName(),
          planSheetName: planSheet.getName(),
          planRowNumber: targetPlanRow,
          mergedRemark: mergedRemark,
          changeParts: changeParts,
          pkSheetFound: Boolean(pkSheet),
          pkSheetName: pkSheet ? pkSheet.getName() : '',
          pkResult: pkResult,
          serverTime: new Date().toISOString(),
        },
      });
    }

    if (action === 'upsertA1Row') {
      const adminAuth = verifyAdminJwt(body.authToken);
      if (!adminAuth.ok) {
        return jsonResponse({ok: false, error: adminAuth.error});
      }
      const a1TargetName = String(body.a1SheetName || DEFAULT_A1_SHEET).trim();
      const a1Sheet = findSheetFlexible(ss, a1TargetName, [
        'master',
        'quycach',
      ]);
      if (!a1Sheet) {
        return jsonResponse({
          ok: false,
          error: 'A1_SHEET_NOT_FOUND: ' + a1TargetName,
        });
      }
      const mode = String(body.mode || 'create').trim();
      const resA1 = upsertA1RowOnSheet(
        a1Sheet,
        mode,
        body.originalMatch || {},
        body.rowData || {},
        {forceOverwrite: Boolean(body.forceOverwrite)},
      );
      if (!resA1.ok) {
        const errPayload = {ok: false, error: resA1.error};
        if (resA1.conflict) errPayload.conflict = resA1.conflict;
        return jsonResponse(errPayload);
      }
      return jsonResponse({
        ok: true,
        data: Object.assign(
          {
            spreadsheetName: ss.getName(),
            a1SheetName: a1Sheet.getName(),
            serverTime: new Date().toISOString(),
          },
          resA1,
        ),
      });
    }

    if (action === 'deleteA1Row') {
      const adminAuth = verifyAdminJwt(body.authToken);
      if (!adminAuth.ok) {
        return jsonResponse({ok: false, error: adminAuth.error});
      }
      const a1TargetName = String(body.a1SheetName || DEFAULT_A1_SHEET).trim();
      const a1Sheet = findSheetFlexible(ss, a1TargetName, [
        'master',
        'quycach',
      ]);
      if (!a1Sheet) {
        return jsonResponse({
          ok: false,
          error: 'A1_SHEET_NOT_FOUND: ' + a1TargetName,
        });
      }
      const resDel = deleteA1RowOnSheet(a1Sheet, body.targetMatch || {});
      if (!resDel.ok) {
        return jsonResponse({ok: false, error: resDel.error});
      }
      return jsonResponse({
        ok: true,
        data: Object.assign(
          {
            spreadsheetName: ss.getName(),
            a1SheetName: a1Sheet.getName(),
            serverTime: new Date().toISOString(),
          },
          resDel,
        ),
      });
    }

    return jsonResponse({
      ok: false,
      error: 'UNKNOWN_POST_ACTION',
    });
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

// ======================= UPDATE PLAN SHIP + IN-PLACE PK SYNC =======================
function formatShortDateGs(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return String(iso || '');
  return m[3] + '/' + m[2];
}

function buildEditChangePartsGs(prevRow, nextRow) {
  const parts = [];
  const prevQty = Number(prevRow.qty) || 0;
  const nextQty = Number(nextRow.qty) || 0;
  if (prevQty !== nextQty) {
    parts.push('SL: ' + prevQty + '→' + nextQty);
  }
  const prevDate = cleanCellText(prevRow.shipDate);
  const nextDate = cleanCellText(nextRow.shipDate);
  if (prevDate !== nextDate) {
    parts.push(
      'Ngày: ' +
        (formatShortDateGs(prevDate) || 'trống') +
        '→' +
        (formatShortDateGs(nextDate) || 'trống'),
    );
  }
  const prevSku = cleanCellText(prevRow.sku).toUpperCase();
  const nextSku = cleanCellText(nextRow.sku).toUpperCase();
  if (prevSku !== nextSku) {
    parts.push('SKU: ' + (prevSku || 'trống') + '→' + (nextSku || 'trống'));
  }
  const prevDn = cleanCellText(prevRow.dn);
  const nextDn = cleanCellText(nextRow.dn);
  if (prevDn !== nextDn) {
    parts.push('DN: ' + (prevDn || 'trống') + '→' + (nextDn || 'trống'));
  }
  const prevCountry = cleanCellText(prevRow.country).toUpperCase();
  const nextCountry = cleanCellText(nextRow.country).toUpperCase();
  if (prevCountry !== nextCountry) {
    parts.push(
      'CT: ' + (prevCountry || 'trống') + '→' + (nextCountry || 'trống'),
    );
  }
  const prevFwd = cleanCellText(prevRow.forwarder);
  const nextFwd = cleanCellText(nextRow.forwarder);
  if (prevFwd !== nextFwd) {
    parts.push('FWD: ' + (prevFwd || 'trống') + '→' + (nextFwd || 'trống'));
  }
  const prevType = cleanCellText(prevRow.ncuCu).toUpperCase();
  const nextType = cleanCellText(nextRow.ncuCu).toUpperCase();
  if (prevType !== nextType) {
    parts.push('Loại: ' + (prevType || 'trống') + '→' + (nextType || 'trống'));
  }
  return parts;
}

/**
 * Khi có thay đổi QTY / Ngày / SKU / DN / ... -> giữ nguyên Remark gốc và nối tiếp thẻ `[Sửa ...]`.
 * Khi KHÔNG thay đổi trường nào khác (chỉ sửa/xóa trực tiếp ô Remark) -> ghi Y NGUYÊN nội dung người dùng nhập/xóa.
 */
function mergeRemarkForEditGs(
  existingRemark,
  userRemarkInput,
  changeParts,
  maxLen,
) {
  const limit = maxLen || 500;
  const existing = cleanCellText(existingRemark);
  const userText = cleanCellText(userRemarkInput);
  const cleanedUserText =
    userText.replace(/[\s|;,\-–—]+/g, '') === '' ? '' : userText;
  const changes = Array.isArray(changeParts) ? changeParts : [];

  if (changes.length === 0) {
    return cleanedUserText.slice(0, limit);
  }

  const noteText = '[Sửa ' + changes.join('; ') + ']';

  let base = '';
  if (!existing) {
    base = cleanedUserText;
  } else if (!cleanedUserText || cleanedUserText === existing) {
    base = existing;
  } else if (cleanedUserText.indexOf(existing) === 0) {
    const suffix = cleanedUserText
      .slice(existing.length)
      .replace(/^[\s|;,\-–—]+/, '')
      .trim();
    base = suffix ? existing + ' | ' + suffix : existing;
  } else if (cleanedUserText.indexOf(existing) !== -1) {
    base = cleanedUserText;
  } else {
    base = existing + ' | ' + cleanedUserText;
  }

  let result = base ? base + ' | ' + noteText : noteText;

  if (result.length > limit) {
    const firstSep = result.indexOf(' | ');
    const head = firstSep > 0 ? result.slice(0, firstSep) : '';
    if (head && noteText && head.length + noteText.length + 10 <= limit) {
      result = head + ' | ... | ' + noteText;
    } else if (noteText && noteText.length + 4 <= limit) {
      const remain = limit - noteText.length - 6;
      result = result.slice(0, Math.max(0, remain)).trim() + '… | ' + noteText;
    } else {
      result = result.slice(0, limit);
    }
  }
  return result;
}

function normMatchKey(val) {
  return cleanCellText(val).toUpperCase();
}

/**
 * Tìm chính xác dòng cần sửa trên Plan ship (chống lệch dòng khi có người khác vừa chèn/xóa dòng).
 */
function findPlanRowForUpdate(planSheet, cols, minDataRow, originalMatch, tz) {
  const maxRow = planSheet.getLastRow();
  if (maxRow < minDataRow) return -1;

  const targetSku = normMatchKey(originalMatch && originalMatch.sku);
  const targetDn = normMatchKey(originalMatch && originalMatch.dn);
  const targetDate = cleanCellText(originalMatch && originalMatch.shipDate);
  const targetQty = Number(originalMatch && originalMatch.qty) || 0;
  const hintRow = parseInt(originalMatch && originalMatch.rowNumber, 10) || 0;

  const maxCol = Math.max(
    cols.sku,
    cols.dn,
    cols.shipDate,
    cols.qty,
    cols.remark,
    1,
  );
  const numRows = maxRow - minDataRow + 1;
  const values = planSheet.getRange(minDataRow, 1, numRows, maxCol).getValues();

  const matchesSkuDn = function (row) {
    const rSku = cols.sku >= 1 ? normMatchKey(row[cols.sku - 1]) : '';
    const rDn = cols.dn >= 1 ? normMatchKey(row[cols.dn - 1]) : '';
    return rSku === targetSku && rDn === targetDn;
  };

  // 1. Ưu tiên dòng gợi ý nếu còn khớp SKU + DN
  if (hintRow >= minDataRow && hintRow <= maxRow) {
    const idx = hintRow - minDataRow;
    if (matchesSkuDn(values[idx])) {
      return hintRow;
    }
  }

  // 2. Quét toàn bộ sheet nếu dòng đã bị xê dịch (khớp SKU + DN + ưu tiên thêm ngày & SL)
  let fallbackRow = -1;
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!matchesSkuDn(row)) continue;
    const rDate =
      cols.shipDate >= 1 ? toIsoDate(row[cols.shipDate - 1], tz) : '';
    const rQty = cols.qty >= 1 ? toNumber(row[cols.qty - 1], 0) : 0;
    if (
      (!targetDate || rDate === targetDate) &&
      (!targetQty || rQty === targetQty)
    ) {
      return minDataRow + i;
    }
    if (fallbackRow === -1) fallbackRow = minDataRow + i;
  }
  return fallbackRow;
}

/**
 * Tìm tất cả các dòng trên Check sheet PK khớp với (oldDn, oldSku).
 * Tuyệt đối không quét bằng DN rỗng để tránh sửa nhầm các dòng trống!
 */
function countPlanRowsBySkuDn(planSheet, cols, minDataRow, sku, dn) {
  const dnKey = normMatchKey(dn);
  const skuKey = normMatchKey(sku);
  if (!dnKey || !skuKey) return 0;
  const maxRow = planSheet.getLastRow();
  if (maxRow < minDataRow) return 0;
  const maxCol = Math.max(cols.sku || 1, cols.dn || 1, 1);
  const values = planSheet
    .getRange(minDataRow, 1, maxRow - minDataRow + 1, maxCol)
    .getValues();
  let count = 0;
  for (let i = 0; i < values.length; i++) {
    const rSku = cols.sku >= 1 ? normMatchKey(values[i][cols.sku - 1]) : '';
    const rDn = cols.dn >= 1 ? normMatchKey(values[i][cols.dn - 1]) : '';
    if (rSku === skuKey && rDn === dnKey) count++;
  }
  return count;
}

function pickUniquePkRowByQty(pkSheet, indices, colPkQty, expectedQty) {
  if (!indices || indices.length === 0 || colPkQty < 1) return [];
  const target = toNumber(expectedQty, -1);
  if (target <= 0) return [];
  const firstRow = Math.min.apply(null, indices);
  const lastRow = Math.max.apply(null, indices);
  const qtyVals = pkSheet
    .getRange(firstRow, colPkQty, lastRow - firstRow + 1, 1)
    .getValues();
  const matches = [];
  for (let i = 0; i < indices.length; i++) {
    const r = indices[i];
    const q = toNumber(qtyVals[r - firstRow][0], -1);
    if (q === target) matches.push(r);
  }
  return matches.length === 1 ? matches : [];
}

function findPkRowIndicesForTarget(
  pkSheet,
  colPkDn,
  colPkSku,
  minPkRow,
  oldDn,
  oldSku,
) {
  const dnKey = normMatchKey(oldDn);
  const skuKey = normMatchKey(oldSku);
  if (!dnKey) return [];

  const maxRow = pkSheet.getLastRow();
  if (maxRow < minPkRow) return [];

  const maxCol = Math.max(colPkDn, colPkSku || 1, 1);
  const values = pkSheet
    .getRange(minPkRow, 1, maxRow - minPkRow + 1, maxCol)
    .getValues();

  const indices = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const rDn = colPkDn >= 1 ? normMatchKey(row[colPkDn - 1]) : '';
    if (rDn !== dnKey) continue;
    if (colPkSku >= 1 && skuKey) {
      const rSku = normMatchKey(row[colPkSku - 1]);
      if (rSku && rSku !== skuKey) continue;
    }
    indices.push(minPkRow + i);
  }
  return indices;
}

/**
 * Cập nhật tại chỗ các dòng Check sheet PK khi sửa 1 dòng ở ĐẦU / GIỮA / CUỐI / RỜI RẠC:
 *  - oldCount === newCount: ghi đè trực tiếp
 *  - newCount > oldCount  : ghi đè oldCount dòng + insertRowsAfter (nếu ở giữa/đầu) + copy công thức
 *  - newCount < oldCount  : ghi đè newCount dòng + xóa dòng dư từ DƯỚI LÊN TRÊN
 *  - oldCount === 0       : ghi nối xuống cuối sheet
 *  - newCount === 0       : xóa hết oldIndices từ dưới lên trên
 */
function syncPkRowsInPlace(
  pkSheet,
  oldIndices,
  newPkRows,
  colPkDn,
  colPkQty,
  pkMinRow,
) {
  const oldList = Array.isArray(oldIndices)
    ? oldIndices.slice().sort(function (a, b) {
        return a - b;
      })
    : [];
  const nextRows = Array.isArray(newPkRows) ? newPkRows : [];
  const oldCount = oldList.length;
  const newCount = nextRows.length;

  const pkInputCols = [colPkDn, colPkQty].filter(function (c) {
    return c >= 1;
  });
  const lastPkData = findLastDataRowByCols(
    pkSheet,
    pkInputCols.length ? pkInputCols : [8, 15],
    pkMinRow,
  );
  const templateRow =
    oldCount > 0
      ? oldList[oldList.length - 1]
      : lastPkData >= pkMinRow
        ? lastPkData
        : pkMinRow;

  const writeRow = function (rowNum, item) {
    if (colPkDn >= 1) {
      pkSheet
        .getRange(rowNum, colPkDn, 1, 1)
        .setValue(normalizeDnValue(item.dn));
    }
    if (colPkQty >= 1) {
      pkSheet
        .getRange(rowNum, colPkQty, 1, 1)
        .setValue(Number(item.palletQty) || 0);
    }
  };

  let inserted = 0;
  let deleted = 0;
  let finalIndices = [];
  let action = 'none';

  if (oldCount === 0 && newCount > 0) {
    // Chưa có dòng nào bên PK -> nối cuối
    action = 'append';
    const startRow = lastPkData + 1;
    if (colPkDn >= 1) {
      pkSheet.getRange(startRow, colPkDn, newCount, 1).setValues(
        nextRows.map(function (r) {
          return [normalizeDnValue(r.dn)];
        }),
      );
    }
    if (colPkQty >= 1) {
      pkSheet.getRange(startRow, colPkQty, newCount, 1).setValues(
        nextRows.map(function (r) {
          return [Number(r.palletQty) || 0];
        }),
      );
    }
    const maxPkCol = Math.max(
      pkSheet.getLastColumn(),
      Math.max.apply(null, pkInputCols),
      18,
    );
    ensureFormulasInRanges(
      pkSheet,
      templateRow,
      startRow,
      newCount,
      buildFormulaRangesExcludingCols(maxPkCol, pkInputCols),
      pkMinRow,
    );
    for (let i = 0; i < newCount; i++) finalIndices.push(startRow + i);
    inserted = newCount;
    if (newCount >= 2) {
      applyMultiPalletColors(pkSheet, startRow, nextRows, lastPkData);
    }
  } else if (newCount === 0 && oldCount > 0) {
    // Xóa hết các dòng cũ từ dưới lên trên
    action = 'delete';
    const desc = oldList.slice().sort(function (a, b) {
      return b - a;
    });
    for (let i = 0; i < desc.length; i++) {
      pkSheet.deleteRow(desc[i]);
    }
    deleted = desc.length;
  } else if (oldCount === newCount && oldCount > 0) {
    // Số pallet không đổi -> ghi đè tại chỗ (0 insert, 0 delete)
    action = 'replace';
    for (let i = 0; i < newCount; i++) {
      writeRow(oldList[i], nextRows[i]);
    }
    finalIndices = oldList.slice();
    if (newCount === 1) {
      pkSheet.getRange(oldList[0], 5, 1, 14).setBackground(null);
    }
  } else if (newCount > oldCount) {
    // Số pallet TĂNG -> ghi đè oldCount dòng + chèn thêm ngay sau oldList[last]
    action = 'expand';
    for (let i = 0; i < oldCount; i++) {
      writeRow(oldList[i], nextRows[i]);
      finalIndices.push(oldList[i]);
    }
    const insertAfterRow = oldList[oldCount - 1];
    const extra = newCount - oldCount;
    const isMiddle = insertAfterRow < lastPkData;
    if (isMiddle) {
      pkSheet.insertRowsAfter(insertAfterRow, extra);
    }
    const extraStartRow = insertAfterRow + 1;
    const extraSlice = nextRows.slice(oldCount);
    if (colPkDn >= 1) {
      pkSheet.getRange(extraStartRow, colPkDn, extra, 1).setValues(
        extraSlice.map(function (r) {
          return [normalizeDnValue(r.dn)];
        }),
      );
    }
    if (colPkQty >= 1) {
      pkSheet.getRange(extraStartRow, colPkQty, extra, 1).setValues(
        extraSlice.map(function (r) {
          return [Number(r.palletQty) || 0];
        }),
      );
    }
    const maxPkCol = Math.max(
      pkSheet.getLastColumn(),
      Math.max.apply(null, pkInputCols),
      18,
    );
    ensureFormulasInRanges(
      pkSheet,
      insertAfterRow,
      extraStartRow,
      extra,
      buildFormulaRangesExcludingCols(maxPkCol, pkInputCols),
      pkMinRow,
    );
    for (let j = 0; j < extra; j++) finalIndices.push(extraStartRow + j);
    inserted = extra;

    // Tô cùng 1 màu pastel cho toàn bộ các pallet của nhóm (dù liền kề hay không)
    const paletteLen = MULTI_PALLET_COLORS.length;
    const color = MULTI_PALLET_COLORS[Math.floor(Math.random() * paletteLen)];
    for (let m = 0; m < finalIndices.length; m++) {
      pkSheet.getRange(finalIndices[m], 5, 1, 14).setBackground(color);
    }
  } else if (newCount < oldCount) {
    // Số pallet GIẢM -> ghi đè newCount dòng + xóa các dòng thừa từ DƯỚI LÊN TRÊN
    action = 'shrink';
    for (let i = 0; i < newCount; i++) {
      writeRow(oldList[i], nextRows[i]);
      finalIndices.push(oldList[i]);
    }
    const toDelete = oldList.slice(newCount).sort(function (a, b) {
      return b - a;
    });
    for (let d = 0; d < toDelete.length; d++) {
      pkSheet.deleteRow(toDelete[d]);
    }
    deleted = toDelete.length;

    if (newCount === 1) {
      pkSheet.getRange(finalIndices[0], 5, 1, 14).setBackground(null);
    } else if (newCount >= 2) {
      const color =
        MULTI_PALLET_COLORS[
          Math.floor(Math.random() * MULTI_PALLET_COLORS.length)
        ];
      for (let m = 0; m < finalIndices.length; m++) {
        pkSheet.getRange(finalIndices[m], 5, 1, 14).setBackground(color);
      }
    }
  }

  return {
    action: action,
    inserted: inserted,
    deleted: deleted,
    finalIndices: finalIndices,
  };
}

// ======================= MASTER A1 CRUD (ADMIN ONLY) =======================
function getA1Layout(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(Math.max(sheet.getLastColumn(), 17), 40);
  const scanRows = Math.min(Math.max(lastRow, 1), 10);
  const grid = sheet.getRange(1, 1, scanRows, lastCol).getValues();

  let headerIdx = -1;
  for (let i = 0; i < grid.length; i++) {
    const norms = grid[i].map(normHeader);
    if (
      norms.indexOf('sku') !== -1 &&
      (norms.indexOf('ct') !== -1 || norms.indexOf('model') !== -1)
    ) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx === -1) headerIdx = 1;

  const header = (grid[headerIdx] || []).map(normHeader);
  const col1 = function (cands, fallback0) {
    for (let k = 0; k < cands.length; k++) {
      const c = cands[k];
      for (let i = 0; i < header.length; i++) {
        if (header[i] === c || (header[i] && header[i].indexOf(c) !== -1)) {
          return i + 1; // 1-indexed
        }
      }
    }
    return fallback0 + 1;
  };

  return {
    headerRow: headerIdx + 1,
    minDataRow: headerIdx + 2,
    tt: col1(['tt', 'stt', 'no'], 0),
    model: col1(['model'], 1),
    sku: col1(['sku'], 2),
    ct: col1(['ct'], 3),
    boxLayer: col1(['boxlayer'], 4),
    layerPl: col1(['layerpallet', 'layerfullpl'], 5),
    boxPl: col1(['boxpl', 'boxpallet'], 6),
    qtyPl: col1(['qtypallet', 'qtypl', 'qtyfullpl'], 7),
    boxSize: col1(['boxsize'], 8),
    palletSize: col1(['palletsize'], 10),
    emptyBox: col1(['thungtrong'], 11),
    lid: col1(['nap'], 12),
    sleeve: col1(['quay'], 13),
    cornerTop1: col1(['nepgoctren2'], 14),
    cornerTop2: 16,
    cornerSide: col1(['nepgoccanh4'], 16),
    lastCol: lastCol,
  };
}

function findA1RowBySku(sheet, layout, matchObj) {
  const maxRow = sheet.getLastRow();
  if (maxRow < layout.minDataRow) return -1;
  const targetSku = normMatchKey(matchObj && matchObj.sku);
  if (!targetSku) return -1;
  const hintRow = parseInt(matchObj && matchObj.rowNumber, 10) || 0;

  const values = sheet
    .getRange(layout.minDataRow, layout.sku, maxRow - layout.minDataRow + 1, 1)
    .getValues();

  if (hintRow >= layout.minDataRow && hintRow <= maxRow) {
    if (normMatchKey(values[hintRow - layout.minDataRow][0]) === targetSku) {
      return hintRow;
    }
  }
  for (let i = 0; i < values.length; i++) {
    if (normMatchKey(values[i][0]) === targetSku) {
      return layout.minDataRow + i;
    }
  }
  return -1;
}

function renumberA1TT(sheet, layout) {
  if (layout.tt < 1) return;
  const lastSkuRow = findLastDataRowByCols(
    sheet,
    [layout.sku],
    layout.minDataRow,
  );
  if (lastSkuRow < layout.minDataRow) return;
  const count = lastSkuRow - layout.minDataRow + 1;
  const skuVals = sheet
    .getRange(layout.minDataRow, layout.sku, count, 1)
    .getValues();
  const ttVals = [];
  let seq = 1;
  for (let i = 0; i < count; i++) {
    if (hasMeaningfulValue(skuVals[i][0])) {
      ttVals.push([seq++]);
    } else {
      ttVals.push(['']);
    }
  }
  sheet.getRange(layout.minDataRow, layout.tt, count, 1).setValues(ttVals);
}

function sanitizeA1Payload(raw) {
  const sku = cleanCellText(raw && raw.sku).toUpperCase();
  const model = cleanCellText(raw && raw.model).toUpperCase();
  const ct = Number(
    String(raw && raw.ct != null ? raw.ct : '').replace(/[\s\u00A0,]+/g, ''),
  );
  const boxPerLayer = Number(
    String(raw && raw.boxPerLayer != null ? raw.boxPerLayer : '').replace(
      /[\s\u00A0,]+/g,
      '',
    ),
  );
  const layerPerPallet = Number(
    String(raw && raw.layerPerPallet != null ? raw.layerPerPallet : '').replace(
      /[\s\u00A0,]+/g,
      '',
    ),
  );
  const cleanDim = function (val) {
    return cleanCellText(val);
  };
  const dims = {
    palletSize: cleanDim(raw && raw.palletSize),
    boxSize: cleanDim(raw && raw.boxSize),
    emptyBoxDim: cleanDim(raw && raw.emptyBoxDim),
    lidDim: cleanDim(raw && raw.lidDim),
    sleeveDim: cleanDim(raw && raw.sleeveDim),
    cornerTop1Dim: cleanDim(raw && raw.cornerTop1Dim),
    cornerTop2Dim: cleanDim(raw && raw.cornerTop2Dim),
    cornerSideDim: cleanDim(raw && raw.cornerSideDim),
  };

  if (
    !sku ||
    /^[=+\-@]/.test(sku) ||
    /\s/.test(sku) ||
    sku.length > 80 ||
    /^[\W_]+$/.test(sku)
  ) {
    return {ok: false, error: 'INVALID_A1_DATA: Mã SKU không hợp lệ.'};
  }
  if (model && (/^[=+\-@]/.test(model) || model.length > 40)) {
    return {ok: false, error: 'INVALID_A1_DATA: Model không hợp lệ.'};
  }
  if (!isFinite(ct) || ct <= 0 || Math.floor(ct) !== ct || ct > 100000) {
    return {ok: false, error: 'INVALID_A1_DATA: CT phải là số nguyên dương.'};
  }
  if (
    !isFinite(boxPerLayer) ||
    boxPerLayer <= 0 ||
    Math.floor(boxPerLayer) !== boxPerLayer ||
    boxPerLayer > 10000
  ) {
    return {
      ok: false,
      error: 'INVALID_A1_DATA: Box/layer phải là số nguyên dương.',
    };
  }
  if (
    !isFinite(layerPerPallet) ||
    layerPerPallet <= 0 ||
    Math.floor(layerPerPallet) !== layerPerPallet ||
    layerPerPallet > 1000
  ) {
    return {
      ok: false,
      error: 'INVALID_A1_DATA: Layer/pallet phải là số nguyên dương.',
    };
  }
  if (ct * boxPerLayer * layerPerPallet > 10000000) {
    return {
      ok: false,
      error: "INVALID_A1_DATA: Tổng Q'ty/pallet vượt ngưỡng cho phép.",
    };
  }
  const dimKeys = Object.keys(dims);
  for (let i = 0; i < dimKeys.length; i++) {
    const v = dims[dimKeys[i]];
    if (v && (/^[=+\-@]/.test(v) || v.length > 120)) {
      return {ok: false, error: 'INVALID_A1_DATA: Kích thước không hợp lệ.'};
    }
  }

  return {
    ok: true,
    value: Object.assign(
      {
        model: model,
        sku: sku,
        ct: ct,
        boxPerLayer: boxPerLayer,
        layerPerPallet: layerPerPallet,
      },
      dims,
    ),
  };
}

function buildA1InputColMap(layout, item) {
  const map = {};
  if (layout.model >= 1) map[layout.model] = item.model;
  if (layout.sku >= 1) map[layout.sku] = item.sku;
  if (layout.ct >= 1) map[layout.ct] = item.ct;
  if (layout.boxLayer >= 1) map[layout.boxLayer] = item.boxPerLayer;
  if (layout.layerPl >= 1) map[layout.layerPl] = item.layerPerPallet;
  if (layout.boxSize >= 1) map[layout.boxSize] = item.boxSize;
  if (layout.palletSize >= 1) map[layout.palletSize] = item.palletSize;
  if (layout.emptyBox >= 1) map[layout.emptyBox] = item.emptyBoxDim;
  if (layout.lid >= 1) map[layout.lid] = item.lidDim;
  if (layout.sleeve >= 1) map[layout.sleeve] = item.sleeveDim;
  if (layout.cornerTop1 >= 1) map[layout.cornerTop1] = item.cornerTop1Dim;
  if (layout.cornerTop2 >= 1) map[layout.cornerTop2] = item.cornerTop2Dim;
  if (layout.cornerSide >= 1) map[layout.cornerSide] = item.cornerSideDim;
  return map;
}

/**
 * Ghi gộp các cột input của Master A1 + tự điền Box/PL & Q'ty/pallet (chỉ khi ô chưa có công thức)
 * bằng số lần gọi RPC tối thiểu (gom theo đoạn cột liền kề, không bao giờ ghi đè công thức!).
 */
function writeA1RowBatched(sheet, layout, rowNum, item, includeComputed) {
  const writeMap = buildA1InputColMap(layout, item);
  if (includeComputed) {
    const boxPerPl = item.boxPerLayer * item.layerPerPallet;
    const qtyPerPl = boxPerPl * item.ct;
    const computedCols = [];
    if (layout.boxPl >= 1)
      computedCols.push({col: layout.boxPl, val: boxPerPl});
    if (layout.qtyPl >= 1)
      computedCols.push({col: layout.qtyPl, val: qtyPerPl});
    if (computedCols.length > 0) {
      const minC = Math.min.apply(
        null,
        computedCols.map(function (c) {
          return c.col;
        }),
      );
      const maxC = Math.max.apply(
        null,
        computedCols.map(function (c) {
          return c.col;
        }),
      );
      const fRange = sheet.getRange(rowNum, minC, 1, maxC - minC + 1);
      const formulas =
        fRange && typeof fRange.getFormulas === 'function'
          ? fRange.getFormulas()[0] || []
          : [];
      for (let i = 0; i < computedCols.length; i++) {
        const c = computedCols[i];
        const f = formulas[c.col - minC];
        if (!f) {
          writeMap[c.col] = c.val;
        }
      }
    }
  }
  return writeContiguousCells(sheet, rowNum, writeMap);
}

function writeA1InputCells(sheet, layout, rowNum, item) {
  return writeA1RowBatched(sheet, layout, rowNum, item, false);
}

/**
 * Đảm bảo 2 cột tính toán Box/PL và Q'ty/pallet luôn có giá trị đúng:
 * nếu ô chưa có công thức (sheet A1 lưu số cứng) thì tự ghi trực tiếp kết quả tính.
 */
function ensureA1ComputedValues(sheet, layout, rowNum, item) {
  const boxPerPl = item.boxPerLayer * item.layerPerPallet;
  const qtyPerPl = boxPerPl * item.ct;
  const computedCols = [];
  if (layout.boxPl >= 1) computedCols.push({col: layout.boxPl, val: boxPerPl});
  if (layout.qtyPl >= 1) computedCols.push({col: layout.qtyPl, val: qtyPerPl});
  if (computedCols.length === 0) return;

  const minC = Math.min.apply(
    null,
    computedCols.map(function (c) {
      return c.col;
    }),
  );
  const maxC = Math.max.apply(
    null,
    computedCols.map(function (c) {
      return c.col;
    }),
  );
  const fRange = sheet.getRange(rowNum, minC, 1, maxC - minC + 1);
  const formulas =
    fRange && typeof fRange.getFormulas === 'function'
      ? fRange.getFormulas()[0] || []
      : [];
  const writeMap = {};
  for (let i = 0; i < computedCols.length; i++) {
    const c = computedCols[i];
    if (!formulas[c.col - minC]) {
      writeMap[c.col] = c.val;
    }
  }
  if (Object.keys(writeMap).length > 0) {
    writeContiguousCells(sheet, rowNum, writeMap);
  }
}

/**
 * Kiểm tra xung đột dữ liệu (Optimistic Locking) cho dòng Plan ship trước khi ghi đè.
 * Trả về null nếu dữ liệu trên Sheet khớp với snapshot người dùng mở modal;
 * ngược lại trả object conflict chứa danh sách trường bị thay đổi và giá trị mới nhất.
 */
function detectPlanRowConflict(currentRow, expectedSnapshot, rowNumber) {
  if (!expectedSnapshot || typeof expectedSnapshot !== 'object') return null;
  const fields = [
    {key: 'shipDate', label: 'Ship date', type: 'text'},
    {key: 'sku', label: 'Mã hàng (SKU)', type: 'upper'},
    {key: 'qty', label: "Q'ty", type: 'num'},
    {key: 'dn', label: 'DN', type: 'text'},
    {key: 'remark', label: 'Remark', type: 'text'},
    {key: 'country', label: 'Country', type: 'upper'},
    {key: 'forwarder', label: 'Forwarder', type: 'text'},
    {key: 'ncuCu', label: 'NCU/CU', type: 'upper'},
  ];
  const diffs = [];
  for (let i = 0; i < fields.length; i++) {
    const f = fields[i];
    if (expectedSnapshot[f.key] === undefined) continue;
    let expVal;
    let curVal;
    if (f.type === 'num') {
      expVal = toNumber(expectedSnapshot[f.key], 0);
      curVal = toNumber(currentRow[f.key], 0);
    } else if (f.type === 'upper') {
      expVal = cleanCellText(expectedSnapshot[f.key]).toUpperCase();
      curVal = cleanCellText(currentRow[f.key]).toUpperCase();
    } else {
      expVal = cleanCellText(expectedSnapshot[f.key]);
      curVal = cleanCellText(currentRow[f.key]);
    }
    if (expVal !== curVal) {
      diffs.push({
        field: f.key,
        label: f.label,
        expected: expVal,
        actual: curVal,
      });
    }
  }
  if (diffs.length === 0) return null;
  return {
    target: 'plan',
    rowNumber: rowNumber,
    diffs: diffs,
    latestRow: currentRow,
  };
}

function readA1RowSnapshot(sheet, layout, rowNum) {
  const maxCol = Math.max(
    layout.model || 0,
    layout.sku || 0,
    layout.ct || 0,
    layout.boxLayer || 0,
    layout.layerPl || 0,
    layout.boxSize || 0,
    layout.palletSize || 0,
    layout.emptyBox || 0,
    layout.lid || 0,
    layout.sleeve || 0,
    layout.cornerTop1 || 0,
    layout.cornerTop2 || 0,
    layout.cornerSide || 0,
    1,
  );
  const rowValues = sheet.getRange(rowNum, 1, 1, maxCol).getValues()[0] || [];
  const readText = function (col) {
    return col >= 1 ? cleanCellText(rowValues[col - 1]) : '';
  };
  const readNum = function (col) {
    return col >= 1 ? toNumber(rowValues[col - 1], 0) : 0;
  };
  return {
    model: readText(layout.model).toUpperCase(),
    sku: readText(layout.sku).toUpperCase(),
    ct: readNum(layout.ct),
    boxPerLayer: readNum(layout.boxLayer),
    layerPerPallet: readNum(layout.layerPl),
    boxSize: readText(layout.boxSize),
    palletSize: readText(layout.palletSize),
    emptyBoxDim: readText(layout.emptyBox),
    lidDim: readText(layout.lid),
    sleeveDim: readText(layout.sleeve),
    cornerTop1Dim: readText(layout.cornerTop1),
    cornerTop2Dim: readText(layout.cornerTop2),
    cornerSideDim: readText(layout.cornerSide),
  };
}

function detectA1RowConflict(currentRow, expectedSnapshot, rowNumber) {
  if (!expectedSnapshot || typeof expectedSnapshot !== 'object') return null;
  const fields = [
    {key: 'model', label: 'Model', type: 'upper'},
    {key: 'sku', label: 'SKU', type: 'upper'},
    {key: 'ct', label: 'CT', type: 'num'},
    {key: 'boxPerLayer', label: 'Box/layer', type: 'num'},
    {key: 'layerPerPallet', label: 'Layer/pallet', type: 'num'},
    {key: 'palletSize', label: 'Pallet size', type: 'text'},
    {key: 'boxSize', label: 'Box size', type: 'text'},
    {key: 'emptyBoxDim', label: 'Thùng trống', type: 'text'},
    {key: 'lidDim', label: 'Nắp', type: 'text'},
    {key: 'sleeveDim', label: 'Vách', type: 'text'},
    {key: 'cornerTop1Dim', label: 'Góc trên 1', type: 'text'},
    {key: 'cornerTop2Dim', label: 'Góc trên 2', type: 'text'},
    {key: 'cornerSideDim', label: 'Góc cạnh', type: 'text'},
  ];
  const diffs = [];
  for (let i = 0; i < fields.length; i++) {
    const f = fields[i];
    if (expectedSnapshot[f.key] === undefined) continue;
    let expVal;
    let curVal;
    if (f.type === 'num') {
      expVal = toNumber(expectedSnapshot[f.key], 0);
      curVal = toNumber(currentRow[f.key], 0);
    } else if (f.type === 'upper') {
      expVal = cleanCellText(expectedSnapshot[f.key]).toUpperCase();
      curVal = cleanCellText(currentRow[f.key]).toUpperCase();
    } else {
      expVal = cleanCellText(expectedSnapshot[f.key]);
      curVal = cleanCellText(currentRow[f.key]);
    }
    if (expVal !== curVal) {
      diffs.push({
        field: f.key,
        label: f.label,
        expected: expVal,
        actual: curVal,
      });
    }
  }
  if (diffs.length === 0) return null;
  return {
    target: 'a1',
    rowNumber: rowNumber,
    diffs: diffs,
    latestRow: currentRow,
  };
}

function upsertA1RowOnSheet(sheet, mode, originalMatch, rawData, options) {
  const checked = sanitizeA1Payload(rawData);
  if (!checked.ok) return checked;
  const item = checked.value;
  const layout = getA1Layout(sheet);
  const forceOverwrite = Boolean(options && options.forceOverwrite);
  const inputCols = [
    layout.tt,
    layout.model,
    layout.sku,
    layout.ct,
    layout.boxLayer,
    layout.layerPl,
    layout.boxSize,
    layout.palletSize,
    layout.emptyBox,
    layout.lid,
    layout.sleeve,
    layout.cornerTop1,
    layout.cornerTop2,
    layout.cornerSide,
  ].filter(function (c) {
    return c >= 1;
  });

  if (mode === 'update') {
    const targetRow = findA1RowBySku(sheet, layout, originalMatch);
    if (targetRow === -1) {
      return {ok: false, error: 'SKU_NOT_FOUND'};
    }
    if (!forceOverwrite && originalMatch && originalMatch.expected) {
      const currentA1 = readA1RowSnapshot(sheet, layout, targetRow);
      const a1Conflict = detectA1RowConflict(
        currentA1,
        originalMatch.expected,
        targetRow,
      );
      if (a1Conflict) {
        return {ok: false, error: 'ROW_CONFLICT', conflict: a1Conflict};
      }
    }
    const existingRowForNewSku = findA1RowBySku(sheet, layout, {sku: item.sku});
    if (existingRowForNewSku !== -1 && existingRowForNewSku !== targetRow) {
      return {ok: false, error: 'SKU_EXISTS: ' + item.sku};
    }
    writeA1RowBatched(sheet, layout, targetRow, item, true);
    return {ok: true, mode: 'update', rowNumber: targetRow, item: item};
  }

  // mode === 'create'
  const dupRow = findA1RowBySku(sheet, layout, {sku: item.sku});
  if (dupRow !== -1) {
    return {ok: false, error: 'SKU_EXISTS: ' + item.sku};
  }
  const lastDataRow = findLastDataRowByCols(
    sheet,
    [layout.sku],
    layout.minDataRow,
  );
  const newRow = lastDataRow + 1;
  const templateRow =
    lastDataRow >= layout.minDataRow ? lastDataRow : layout.minDataRow;

  // Ghi gộp input trước để dòng mới tồn tại đầy đủ trên sheet (tương thích mock/Sheets),
  // rồi mới kéo công thức và điền Box/PL / Q'ty/pallet (chỉ khi ô chưa có công thức).
  writeA1RowBatched(sheet, layout, newRow, item, false);
  const formulaRanges = buildFormulaRangesExcludingCols(
    layout.lastCol,
    inputCols,
  );
  ensureFormulasInRanges(
    sheet,
    templateRow,
    newRow,
    1,
    formulaRanges,
    layout.minDataRow,
  );
  ensureA1ComputedValues(sheet, layout, newRow, item);
  renumberA1TT(sheet, layout);
  return {ok: true, mode: 'create', rowNumber: newRow, item: item};
}

function deleteA1RowOnSheet(sheet, targetMatch) {
  const layout = getA1Layout(sheet);
  const targetRow = findA1RowBySku(sheet, layout, targetMatch);
  if (targetRow === -1) {
    return {ok: false, error: 'SKU_NOT_FOUND'};
  }
  const deletedSku = cleanCellText(
    sheet.getRange(targetRow, layout.sku, 1, 1).getValue(),
  );
  sheet.deleteRow(targetRow);
  renumberA1TT(sheet, layout);
  return {ok: true, deletedRowNumber: targetRow, deletedSku: deletedSku};
}
