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
  };
}

function isAuthorized(providedKey) {
  const {apiKey} = getScriptConfig();
  if (!apiKey) return true;
  return String(providedKey || '').trim() === apiKey;
}

function openTargetSpreadsheet() {
  const {spreadsheetId} = getScriptConfig();
  if (spreadsheetId) {
    return SpreadsheetApp.openById(spreadsheetId);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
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

function readA1Sheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(Math.max(sheet.getLastColumn(), 17), 40);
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

function readPlanShipSheet(sheet, tz) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(Math.max(sheet.getLastColumn(), 22), 40);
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
    return {rows: [], headerRow: -1};
  }

  // Hỗ trợ ô tiêu đề gộp dọc 2 dòng (VD: V1:V2 chứa "NCU/CU" nằm ở dòng headerIdx - 1)
  if (cols.ncuCu === -1 && headerIdx > 0) {
    const aboveCols = detectPlanCols(grid[headerIdx - 1]);
    if (aboveCols.ncuCu !== -1) {
      cols.ncuCu = aboveCols.ncuCu;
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
  try {
    const params = (e && e.parameter) || {};
    if (!isAuthorized(params.apiKey)) {
      return jsonResponse({ok: false, error: 'UNAUTHORIZED'});
    }

    const action = String(params.action || 'ping');
    const ss = openTargetSpreadsheet();
    if (!ss) {
      return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
    }
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const a1TargetName = String(params.a1Sheet || DEFAULT_A1_SHEET).trim();
    const planTargetName = String(
      params.planSheet || DEFAULT_PLAN_SHEET,
    ).trim();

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
        const planData = readPlanShipSheet(planSheet, tz);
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
 * Chuẩn hóa DN: nếu toàn chữ số thì lưu dạng số (khớp với DN gốc trong Plan ship & Check sheet PK)
 */
function normalizeDnValue(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  if (/^\d+$/.test(s)) return Number(s);
  return s;
}

/**
 * Tìm dòng dữ liệu thực sự cuối cùng dựa trên các cột chỉ định (bỏ qua dòng chỉ có công thức trống)
 */
function findLastDataRowByCols(sheet, cols, minDataRow) {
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
      if (v !== '' && v !== null && v !== undefined) {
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
      if (missingCount === count) {
        src.copyTo(
          sheet.getRange(startRow, col, count, 1),
          SpreadsheetApp.CopyPasteType.PASTE_FORMULA,
          false,
        );
      } else {
        for (let i = 0; i < count; i++) {
          if (!existingFormulas[i][c]) {
            src.copyTo(
              sheet.getRange(startRow + i, col, 1, 1),
              SpreadsheetApp.CopyPasteType.PASTE_FORMULA,
              false,
            );
          }
        }
      }
    }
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

    lock.waitLock(15000);
    lockAcquired = true;

    const action = String(body.action || '');
    const ss = openTargetSpreadsheet();
    if (!ss) {
      return jsonResponse({ok: false, error: 'SPREADSHEET_NOT_FOUND'});
    }

    if (action === 'appendOrderPacking') {
      const planSheetName = String(
        body.planSheetName || DEFAULT_PLAN_SHEET,
      ).trim();
      const pkSheetName = String(body.pkSheetName || DEFAULT_PK_SHEET).trim();
      const planRows = Array.isArray(body.planRows) ? body.planRows : [];
      const pkRows = Array.isArray(body.pkRows) ? body.pkRows : [];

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

      // 1. Ghi tiếp vào các cột bôi vàng của sheet Plan ship (KHÔNG xóa dữ liệu cũ, KHÔNG đè công thức)
      //    Cột vàng: D(4)=Ship date, H(8)=Mã hàng, I(9)=Q'ty, J(10)=DN,
      //              K(11)=REMARK(SW), L(12)=Country, M(13)=Fowarder, V(22)=NCU/CU
      let planStartRow = 0;
      let planAppended = 0;
      if (planRows.length > 0) {
        const lastPlanData = findLastDataRowByCols(planSheet, [8, 9, 10], 3);
        const templatePlanRow = lastPlanData >= 3 ? lastPlanData : 3;
        planStartRow = lastPlanData + 1;
        planAppended = planRows.length;

        const dVals = planRows.map(function (r) {
          return [parseIsoDateForSheet(r.shipDate)];
        });
        const hToMVals = planRows.map(function (r) {
          return [
            String(r.sku || '').trim(),
            Number(r.qty) || 0,
            normalizeDnValue(r.dn),
            String(r.remark || '').trim(),
            String(r.country || '')
              .trim()
              .toUpperCase(),
            String(r.forwarder || '').trim(),
          ];
        });
        const vVals = planRows.map(function (r) {
          return [
            String(r.ncuCu || '')
              .trim()
              .toUpperCase(),
          ];
        });

        planSheet.getRange(planStartRow, 4, planAppended, 1).setValues(dVals);
        planSheet
          .getRange(planStartRow, 4, planAppended, 1)
          .setNumberFormat('mm/dd/yyyy');
        planSheet
          .getRange(planStartRow, 8, planAppended, 6)
          .setValues(hToMVals);
        planSheet.getRange(planStartRow, 22, planAppended, 1).setValues(vVals);

        // Giữ nguyên / kéo công thức xuống cho các cột công thức: A:C (1..3), E:G (5..7), N:U (14..21)
        ensureFormulasInRanges(
          planSheet,
          templatePlanRow,
          planStartRow,
          planAppended,
          [
            [1, 3],
            [5, 7],
            [14, 21],
          ],
          3,
        );

        // Fallback an toàn cho cột E (SKU ID): nếu cả cột phía trên đều mất công thức thì tự điền =H{row}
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

      // 2. Ghi tiếp các dòng pallet đã chia vào sheet Check sheet PK
      //    CHỈ ghi cột H(8)=DN và O(15)=SL Pallet (cột B,C,D,E,F,G,I,J,L,M,N,P,Q,R là công thức tự động!)
      let pkStartRow = 0;
      let pkAppended = 0;
      if (pkSheet && pkRows.length > 0) {
        const lastPkData = findLastDataRowByCols(pkSheet, [8, 15], 6);
        const templatePkRow = lastPkData >= 6 ? lastPkData : 6;
        pkStartRow = lastPkData + 1;
        pkAppended = pkRows.length;

        const dnVals = pkRows.map(function (r) {
          return [normalizeDnValue(r.dn)];
        });
        const qtyVals = pkRows.map(function (r) {
          return [Number(r.palletQty) || 0];
        });

        pkSheet.getRange(pkStartRow, 8, pkAppended, 1).setValues(dnVals);
        pkSheet.getRange(pkStartRow, 15, pkAppended, 1).setValues(qtyVals);

        // Giữ nguyên / kéo công thức xuống cho B:G (2..7), I:J (9..10), L:N (12..14), P:R (16..18)
        ensureFormulasInRanges(
          pkSheet,
          templatePkRow,
          pkStartRow,
          pkAppended,
          [
            [2, 7],
            [9, 10],
            [12, 14],
            [16, 18],
          ],
          6,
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
