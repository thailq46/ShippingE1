import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

/**
 * Bảng 18 màu pastel dễ nhìn (lấy cảm hứng từ các palette thịnh hành trên Coolors.co),
 * hard-code sẵn để dùng offline trong mạng nội bộ công ty.
 */
export const MULTI_PALLET_COLORS = [
  '#D8F3DC', // Mint Sage
  '#D6E6F2', // Powder Sky
  '#FFF3B0', // Soft Butter
  '#E6DDF7', // Soft Lavender
  '#FDE2C4', // Warm Apricot
  '#CBEAE5', // Seafoam Teal
  '#E8F0C8', // Pistachio Cream
  '#DBE7FF', // Periwinkle Mist
  '#F7E4D4', // Warm Sand
  '#CEF0FA', // Ice Cyan
  '#F2DFF2', // Soft Lilac
  '#FDF0C4', // Vanilla Gold
  '#D5ECD4', // Matcha Pastel
  '#E0E4F5', // Cool Iris
  '#F5E1CE', // Soft Peach
  '#D3ECE8', // Eucalyptus
  '#EDF1D6', // Soft Olive
  '#DCEAF7', // Glacier Blue
];

export function buildMultiPalletGroupKey(row) {
  const sku = normalizeSkuKey(row?.sku);
  const dn = normalizeSkuKey(row?.dn);
  if (sku && dn) return `${sku}|${dn}`;
  return sku || dn || '';
}

/**
 * Tạo Map<groupKey, hexColor> chỉ cho các nhóm SKU + DN có >= 2 pallet.
 * Luân phiên màu trong MULTI_PALLET_COLORS để các nhóm liền nhau không trùng màu.
 */
export function buildMultiPalletColorMap(rows = [], { startIndex } = {}) {
  const counts = new Map();
  const keys = [];
  for (const row of rows) {
    const key = buildMultiPalletGroupKey(row);
    keys.push(key);
    if (key) counts.set(key, (counts.get(key) || 0) + 1);
  }

  const len = MULTI_PALLET_COLORS.length;
  let cursor =
    typeof startIndex === 'number' && Number.isFinite(startIndex)
      ? Math.abs(Math.floor(startIndex)) % len
      : 0;

  const map = new Map();
  for (const key of keys) {
    if (!key || (counts.get(key) || 0) < 2) continue;
    if (!map.has(key)) {
      map.set(key, MULTI_PALLET_COLORS[cursor % len]);
      cursor += 1;
    }
  }
  return map;
}

/**
 * Chuẩn hóa chuỗi SKU để tra cứu (trim + uppercase)
 */
export function normalizeSkuKey(raw) {
  return String(raw ?? '')
    .trim()
    .toUpperCase();
}

export function normalizeText(raw) {
  return String(raw ?? '').trim();
}

export function parseNumeric(raw, fallback = 0) {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const cleaned = String(raw ?? '')
    .trim()
    .replace(/,/g, '')
    .replace(/\s+/g, '');
  if (!cleaned) return fallback;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : fallback;
}

/**
 * Chuẩn hóa ngày về dạng ISO yyyy-mm-dd (hỗ trợ Date, Excel serial, dd/mm/yyyy, yyyy-mm-dd)
 */
export function parseFlexibleDate(value) {
  if (value === null || value === undefined || value === '') return '';

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, '0');
    const d = String(value.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  if (typeof value === 'number' && value > 20000 && value < 80000) {
    // Excel 1900 epoch serial date (pure UTC to avoid timezone off-by-1-day shifts)
    const utcDays = Math.round(value - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(dt.getTime())) {
      const y = dt.getUTCFullYear();
      const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
      const d = String(dt.getUTCDate()).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
  }

  const s = String(value).trim();
  if (!s) return '';

  // yyyy-mm-dd or yyyy/mm/dd
  const isoMatch = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (isoMatch) {
    return `${isoMatch[1]}-${isoMatch[2].padStart(2, '0')}-${isoMatch[3].padStart(2, '0')}`;
  }

  // dd/mm/yyyy or dd-mm-yyyy
  const dmyMatch = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  if (dmyMatch) {
    return `${dmyMatch[3]}-${dmyMatch[2].padStart(2, '0')}-${dmyMatch[1].padStart(2, '0')}`;
  }

  // dd-MMM-yyyy or similar JS-parseable strings
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  return s;
}

export function formatDisplayDate(iso) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return String(iso);
  return `${m[3]}/${m[2]}/${m[1]}`;
}

export function formatShortDate(iso) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return String(iso);
  return `${m[3]}/${m[2]}`;
}

/**
 * Tương đương Excel WEEKNUM(date, 2) (tuần bắt đầu Thứ 2)
 */
export function getExcelWeekNum(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const dt = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (Number.isNaN(dt.getTime())) return '';
  const jan1 = new Date(dt.getFullYear(), 0, 1);
  // Day of week with Monday = 0 .. Sunday = 6
  const jan1Mon = (jan1.getDay() + 6) % 7;
  const diffDays = Math.floor((dt - jan1) / 86400000);
  const week = Math.floor((diffDays + jan1Mon) / 7) + 1;
  return `W${week}`;
}

export function createRowId(prefix = 'row') {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Loại bỏ khoảng trắng 2 đầu (bao gồm \u00A0, tab, newline) và gom khoảng trắng thừa ở giữa.
 */
export function trimCollapseText(val) {
  return String(val ?? '')
    .replace(/[\u00A0\t\r\n]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

function isFormulaInjection(str) {
  return /^[=+\-@]/.test(str);
}

function isValidCalendarDate(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return false;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  if (y < 2020 || y > 2099 || mo < 1 || mo > 12 || d < 1 || d > 31) {
    return false;
  }
  const dt = new Date(Date.UTC(y, mo - 1, d));
  return (
    dt.getUTCFullYear() === y &&
    dt.getUTCMonth() === mo - 1 &&
    dt.getUTCDate() === d
  );
}

/**
 * Chuẩn hóa (trim 2 đầu) và kiểm tra toàn diện dữ liệu khi Thêm/Sửa 1 SKU trong Master A1.
 * Trả về: { ok, errors, value, boxPerPl, qtyPerPallet }
 */
export function validateAndNormalizeA1Input(
  rawInput = {},
  { existingSkuSet = null, currentSku = '' } = {},
) {
  const errors = {};

  const parsePositiveIntField = (rawVal, label, maxLimit) => {
    const cleaned = String(rawVal ?? '')
      .replace(/[\s\u00A0,]+/g, '')
      .trim();
    if (!cleaned) return { ok: false, error: `Vui lòng nhập ${label}.` };
    if (!/^-?\d+(\.\d+)?$/.test(cleaned)) {
      return { ok: false, error: `${label} phải là chữ số hợp lệ.` };
    }
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return { ok: false, error: `${label} không hợp lệ.` };
    if (n <= 0) return { ok: false, error: `${label} phải lớn hơn 0.` };
    if (!Number.isInteger(n)) {
      return { ok: false, error: `${label} phải là số nguyên.` };
    }
    if (n > maxLimit) {
      return {
        ok: false,
        error: `${label} vượt quá giới hạn tối đa (${maxLimit.toLocaleString('en-US')}).`,
      };
    }
    return { ok: true, value: n };
  };

  // 1. SKU (bắt buộc, không trùng, không khoảng trắng giữa, không formula injection)
  const sku = trimCollapseText(rawInput.sku).toUpperCase();
  const currentSkuKey = trimCollapseText(currentSku).toUpperCase();
  if (!sku) {
    errors.sku = 'Vui lòng nhập mã SKU.';
  } else if (isFormulaInjection(sku)) {
    errors.sku = 'SKU không được bắt đầu bằng =, +, - hoặc @.';
  } else if (/\s/.test(sku)) {
    errors.sku = 'SKU không được chứa khoảng trắng ở giữa.';
  } else if (sku.length > 80) {
    errors.sku = 'SKU quá dài (tối đa 80 ký tự).';
  } else if (/^[\W_]+$/.test(sku)) {
    errors.sku = 'SKU phải chứa chữ cái hoặc chữ số hợp lệ.';
  } else if (
    existingSkuSet &&
    sku !== currentSkuKey &&
    existingSkuSet.has(sku)
  ) {
    errors.sku = `Mã SKU "${sku}" đã tồn tại trong Master A1.`;
  }

  // 2. Model (tùy chọn)
  const model = trimCollapseText(rawInput.model).toUpperCase();
  if (model) {
    if (isFormulaInjection(model)) {
      errors.model = 'Model không được bắt đầu bằng =, +, - hoặc @.';
    } else if (model.length > 40) {
      errors.model = 'Model quá dài (tối đa 40 ký tự).';
    }
  }

  // 3. CT / Box per layer / Layer per pallet
  const ctRes = parsePositiveIntField(rawInput.ct, 'CT (pcs/hộp)', 100000);
  const ct = ctRes.ok ? ctRes.value : 0;
  if (!ctRes.ok) errors.ct = ctRes.error;

  const bplRes = parsePositiveIntField(rawInput.boxPerLayer, 'Box / layer', 10000);
  const boxPerLayer = bplRes.ok ? bplRes.value : 0;
  if (!bplRes.ok) errors.boxPerLayer = bplRes.error;

  const lppRes = parsePositiveIntField(rawInput.layerPerPallet, 'Layer / pallet', 1000);
  const layerPerPallet = lppRes.ok ? lppRes.value : 0;
  if (!lppRes.ok) errors.layerPerPallet = lppRes.error;

  const boxPerPl = boxPerLayer * layerPerPallet;
  const qtyPerPallet = boxPerPl * ct;
  if (ct > 0 && boxPerLayer > 0 && layerPerPallet > 0 && qtyPerPallet > 10000000) {
    errors.layerPerPallet = `Tổng Q'ty/pallet (${qtyPerPallet.toLocaleString('en-US')}) vượt ngưỡng an toàn (10,000,000).`;
  }

  // 4. Các trường kích thước (tùy chọn)
  const cleanDimField = (key, label) => {
    const val = trimCollapseText(rawInput[key]);
    if (val) {
      if (isFormulaInjection(val)) {
        errors[key] = `${label} không được bắt đầu bằng =, +, - hoặc @.`;
      } else if (val.length > 120) {
        errors[key] = `${label} quá dài (tối đa 120 ký tự).`;
      }
    }
    return val;
  };

  const palletSize = cleanDimField('palletSize', 'Pallet size');
  const boxSize = cleanDimField('boxSize', 'Box size');
  const emptyBoxDim = cleanDimField('emptyBoxDim', 'Thùng trống');
  const lidDim = cleanDimField('lidDim', 'Nắp');
  const sleeveDim = cleanDimField('sleeveDim', 'Quây');
  const cornerTop1Dim = cleanDimField('cornerTop1Dim', 'Nẹp góc trên 1');
  const cornerTop2Dim = cleanDimField('cornerTop2Dim', 'Nẹp góc trên 2');
  const cornerSideDim = cleanDimField('cornerSideDim', 'Nẹp góc cạnh');

  return {
    ok: Object.keys(errors).length === 0,
    errors,
    boxPerPl,
    qtyPerPallet,
    value: {
      ...(rawInput.id ? { id: rawInput.id } : {}),
      model,
      sku,
      ct,
      boxPerLayer,
      layerPerPallet,
      palletSize,
      boxSize,
      emptyBoxDim,
      lidDim,
      sleeveDim,
      cornerTop1Dim,
      cornerTop2Dim,
      cornerSideDim,
    },
  };
}

/**
 * Chuẩn hóa (trim 2 đầu) và kiểm tra toàn bộ các trường nhập liệu khi thêm/sửa 1 dòng Plan ship.
 * Trả về: { ok, errors: Record<field, string>, warnings: Record<field, string>, value }
 */
export function validateAndNormalizePlanRowInput(rawInput, { existingDnSet = null, currentDn = '' } = {}) {
  const raw = rawInput && typeof rawInput === 'object' ? rawInput : {};
  const errors = {};
  const warnings = {};

  // 1. Ship date
  const shipDateRaw = trimCollapseText(raw.shipDate);
  let shipDate = '';
  if (!shipDateRaw) {
    errors.shipDate = 'Vui lòng chọn ngày Ship (Ship date).';
  } else {
    const parsedIso = parseFlexibleDate(shipDateRaw);
    if (!isValidCalendarDate(parsedIso)) {
      errors.shipDate = 'Ngày Ship không hợp lệ (cần định dạng YYYY-MM-DD hoặc DD/MM/YYYY, năm 2020–2099).';
    } else {
      shipDate = parsedIso;
    }
  }

  // 2. SKU (Mã hàng)
  const skuRaw = trimCollapseText(raw.sku);
  const sku = skuRaw.toUpperCase();
  if (!sku) {
    errors.sku = 'Vui lòng nhập Mã hàng (SKU).';
  } else if (isFormulaInjection(sku)) {
    errors.sku = 'Mã hàng không được bắt đầu bằng =, +, - hoặc @.';
  } else if (sku.length > 80) {
    errors.sku = 'Mã hàng quá dài (tối đa 80 ký tự).';
  } else if (/^[\W_]+$/.test(sku)) {
    errors.sku = 'Mã hàng phải chứa chữ cái hoặc chữ số hợp lệ.';
  } else {
    const skuNorm = sku
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9]/g, '');
    if (skuNorm === 'total' || skuNorm === 'tong') {
      errors.sku = 'Không được dùng từ "TOTAL" hoặc "TỔNG" làm mã hàng.';
    }
  }

  // 3. Q'ty / Số lượng
  const qtyRaw = String(raw.qty ?? '')
    .replace(/[\s\u00A0,]+/g, '')
    .trim();
  let qty = 0;
  if (!qtyRaw) {
    errors.qty = 'Vui lòng nhập số lượng (Q\'ty).';
  } else if (!/^-?\d+(\.\d+)?$/.test(qtyRaw)) {
    errors.qty = 'Số lượng phải là chữ số hợp lệ (VD: 1420).';
  } else {
    const parsedQty = Number(qtyRaw);
    if (!Number.isFinite(parsedQty)) {
      errors.qty = 'Số lượng không hợp lệ.';
    } else if (parsedQty <= 0) {
      errors.qty = 'Số lượng phải lớn hơn 0.';
    } else if (!Number.isInteger(parsedQty)) {
      errors.qty = 'Số lượng phải là số nguyên (không nhập số thập phân).';
    } else if (parsedQty > 10000000) {
      errors.qty = 'Số lượng quá lớn (tối đa 10,000,000).';
    } else {
      qty = parsedQty;
    }
  }

  // 4. DN
  const dnRaw = trimCollapseText(raw.dn);
  let dn = dnRaw;
  if (dn) {
    if (isFormulaInjection(dn)) {
      errors.dn = 'Số DN không được bắt đầu bằng =, +, - hoặc @.';
    } else if (dn.length > 50) {
      errors.dn = 'Số DN quá dài (tối đa 50 ký tự).';
    } else if (/^0+$/.test(dn)) {
      errors.dn = 'Số DN không thể chỉ gồm chữ số 0 (để trống nếu chưa có DN).';
    } else if (/\s/.test(dn)) {
      errors.dn = 'Số DN không được chứa khoảng trắng ở giữa.';
    } else if (
      existingDnSet &&
      dn !== trimCollapseText(currentDn) &&
      existingDnSet.has(dn)
    ) {
      warnings.dn = `Số DN "${dn}" đã tồn tại trong Plan ship.`;
    }
  } else {
    warnings.dn = 'Chưa có số DN — Check sheet PK tra cứu theo số DN nên có thể cần điền sau.';
  }

  // 5. Country
  const country = trimCollapseText(raw.country).toUpperCase();
  if (country) {
    if (isFormulaInjection(country)) {
      errors.country = 'Country không được bắt đầu bằng =, +, - hoặc @.';
    } else if (country.length > 20) {
      errors.country = 'Country quá dài (tối đa 20 ký tự).';
    }
  }

  // 6. Forwarder
  const forwarder = trimCollapseText(raw.forwarder);
  if (forwarder) {
    if (isFormulaInjection(forwarder)) {
      errors.forwarder = 'Forwarder không được bắt đầu bằng =, +, - hoặc @.';
    } else if (forwarder.length > 60) {
      errors.forwarder = 'Forwarder quá dài (tối đa 60 ký tự).';
    }
  }

  // 7. NCU / CU (chấp nhận rỗng, CU, NCU hoặc ghi chú mix thực tế từ file DC như "7/12 CU+NCU, 7/19 CU")
  const ncuCu = trimCollapseText(raw.ncuCu).toUpperCase();
  if (ncuCu) {
    if (isFormulaInjection(ncuCu) || ncuCu.length > 40) {
      errors.ncuCu = 'NCU/CU không hợp lệ (tối đa 40 ký tự).';
    } else if (!/\b(CU|NCU)\b/.test(ncuCu)) {
      errors.ncuCu = 'NCU/CU chỉ chấp nhận: CU, NCU (hoặc ghi chú mix CU/NCU) hoặc để trống.';
    }
  }

  // 8. REMARK
  const remark = trimCollapseText(raw.remark);
  if (remark) {
    if (isFormulaInjection(remark)) {
      errors.remark = 'REMARK không được bắt đầu bằng =, +, - hoặc @.';
    } else if (remark.length > 500) {
      errors.remark = 'REMARK quá dài (tối đa 500 ký tự).';
    }
  }

  return {
    ok: Object.keys(errors).length === 0,
    errors,
    warnings,
    value: {
      ...(raw.id ? { id: raw.id } : {}),
      shipDate,
      sku,
      qty,
      dn,
      country,
      forwarder,
      ncuCu,
      remark,
    },
  };
}

/**
 * So sánh dòng Plan ship cũ và mới để tạo danh sách ghi chú thay đổi ngắn gọn.
 */
export function buildPlanEditChangeParts(prevRow = {}, nextRow = {}) {
  const parts = [];
  const prevQty = Number(prevRow.qty) || 0;
  const nextQty = Number(nextRow.qty) || 0;
  if (prevQty !== nextQty) {
    parts.push(`SL: ${prevQty}→${nextQty}`);
  }
  const prevDate = trimCollapseText(prevRow.shipDate);
  const nextDate = trimCollapseText(nextRow.shipDate);
  if (prevDate !== nextDate) {
    parts.push(`Ngày: ${formatShortDate(prevDate) || 'trống'}→${formatShortDate(nextDate) || 'trống'}`);
  }
  const prevSku = trimCollapseText(prevRow.sku).toUpperCase();
  const nextSku = trimCollapseText(nextRow.sku).toUpperCase();
  if (prevSku !== nextSku) {
    parts.push(`SKU: ${prevSku || 'trống'}→${nextSku || 'trống'}`);
  }
  const prevDn = trimCollapseText(prevRow.dn);
  const nextDn = trimCollapseText(nextRow.dn);
  if (prevDn !== nextDn) {
    parts.push(`DN: ${prevDn || 'trống'}→${nextDn || 'trống'}`);
  }
  const prevCountry = trimCollapseText(prevRow.country).toUpperCase();
  const nextCountry = trimCollapseText(nextRow.country).toUpperCase();
  if (prevCountry !== nextCountry) {
    parts.push(`CT: ${prevCountry || 'trống'}→${nextCountry || 'trống'}`);
  }
  const prevFwd = trimCollapseText(prevRow.forwarder);
  const nextFwd = trimCollapseText(nextRow.forwarder);
  if (prevFwd !== nextFwd) {
    parts.push(`FWD: ${prevFwd || 'trống'}→${nextFwd || 'trống'}`);
  }
  const prevType = trimCollapseText(prevRow.ncuCu).toUpperCase();
  const nextType = trimCollapseText(nextRow.ncuCu).toUpperCase();
  if (prevType !== nextType) {
    parts.push(`Loại: ${prevType || 'trống'}→${nextType || 'trống'}`);
  }
  return parts;
}

/**
 * Khi có thay đổi QTY / Ngày / SKU / DN / ... -> giữ nguyên Remark gốc và nối tiếp thẻ `[Sửa ...]`.
 * Khi KHÔNG thay đổi trường nào khác (chỉ sửa/xóa trực tiếp ô Remark) -> ghi Y NGUYÊN nội dung người dùng nhập/xóa.
 */
export function mergeRemarkForEdit(existingRemark, userRemarkInput, changeParts = [], maxLen = 500) {
  const existing = trimCollapseText(existingRemark);
  const userText = trimCollapseText(userRemarkInput);
  const cleanedUserText =
    userText.replace(/[\s|;,\-–—]+/g, '') === '' ? '' : userText;
  const changes = Array.isArray(changeParts) ? changeParts : [];

  if (changes.length === 0) {
    return cleanedUserText.slice(0, maxLen);
  }

  const noteText = `[Sửa ${changes.join('; ')}]`;

  let base = '';
  if (!existing) {
    base = cleanedUserText;
  } else if (!cleanedUserText || cleanedUserText === existing) {
    base = existing;
  } else if (cleanedUserText.startsWith(existing)) {
    const suffix = cleanedUserText
      .slice(existing.length)
      .replace(/^[\s|;,\-–—]+/, '')
      .trim();
    base = suffix ? `${existing} | ${suffix}` : existing;
  } else if (cleanedUserText.includes(existing)) {
    base = cleanedUserText;
  } else {
    base = `${existing} | ${cleanedUserText}`;
  }

  let result = base ? `${base} | ${noteText}` : noteText;

  if (result.length > maxLen) {
    const firstSep = result.indexOf(' | ');
    const head = firstSep > 0 ? result.slice(0, firstSep) : '';
    if (head && noteText && head.length + noteText.length + 10 <= maxLen) {
      result = `${head} | ... | ${noteText}`;
    } else if (noteText && noteText.length + 4 <= maxLen) {
      const remain = maxLen - noteText.length - 6;
      result = `${result.slice(0, Math.max(0, remain)).trim()}… | ${noteText}`;
    } else {
      result = result.slice(0, maxLen);
    }
  }
  return result;
}

/**
 * Tạo map tra cứu nhanh A1 theo SKU (viết hoa)
 */
export function buildA1Map(a1Rows = []) {
  const map = new Map();
  for (const row of a1Rows) {
    const key = normalizeSkuKey(row.sku);
    if (!key) continue;
    // Giữ bản ghi đầu tiên nếu trùng (giống VLOOKUP của Excel)
    if (!map.has(key)) {
      map.set(key, row);
    }
  }
  return map;
}

/**
 * Chuẩn hóa tên Forwarder để so sánh DHL Express
 */
export function isDhlExpress(forwarder) {
  const f = normalizeText(forwarder).toLowerCase();
  return f === 'dhl express' || f === 'dhl';
}

/**
 * Tính toán toàn bộ cột công thức trên sheet Plan ship (A..V) từ dữ liệu đầu vào màu vàng
 */
export function computePlanShipRow(inputRow, a1Map) {
  const shipDate = parseFlexibleDate(inputRow.shipDate);
  const sku = normalizeText(inputRow.sku);
  const qty = Math.max(0, Math.round(parseNumeric(inputRow.qty, 0) * 1000) / 1000);
  const dn = normalizeText(inputRow.dn);
  const remark = normalizeText(inputRow.remark);
  const country = normalizeText(inputRow.country).toUpperCase();
  const forwarder = normalizeText(inputRow.forwarder);
  const ncuCu = normalizeText(inputRow.ncuCu).toUpperCase();

  // Cột A: IF(L="JP", E&"-JP", E)
  const keySku = sku ? (country === 'JP' ? `${sku}-JP` : sku) : '';
  const skuId = sku;
  const skuNorm = normalizeSkuKey(sku);
  const keyNorm = normalizeSkuKey(keySku);

  const baseMaster = a1Map.get(skuNorm) || null;
  const jpMaster = country === 'JP' ? a1Map.get(keyNorm) || null : null;
  // Ưu tiên bản ghi -JP cho quy cách pallet & thùng/tầng (và fix bug Excel cũ cho cả Pallet size!)
  const palletMaster = jpMaster || baseMaster;

  const model = baseMaster?.model || palletMaster?.model || '';
  const modelDes = model && sku ? `${model}-${sku.slice(-2)}` : '';
  const ct = parseNumeric(baseMaster?.ct || palletMaster?.ct, 0);
  const boxPerLayer = parseNumeric(palletMaster?.boxPerLayer, 0);
  const layerPerFullPL = parseNumeric(palletMaster?.layerPerPallet, 0);
  const boxPerFullPL = boxPerLayer > 0 && layerPerFullPL > 0 ? boxPerLayer * layerPerFullPL : 0;
  const qtyPerFullPL = boxPerFullPL > 0 && ct > 0 ? boxPerFullPL * ct : 0;
  const palletSize = palletMaster?.palletSize || '';

  const fullBoxes = ct > 0 ? Math.floor(qty / ct) : 0;
  const oddBoxes = ct > 0 ? Math.max(0, Math.ceil(qty / ct) - fullBoxes) : 0;
  const totalPallets =
    qty > 0 && qtyPerFullPL > 0
      ? Math.floor(qty / qtyPerFullPL) + (qty % qtyPerFullPL > 0 ? 1 : 0)
      : qty > 0
        ? 1
        : 0;

  return {
    id: inputRow.id || createRowId('ps'),
    // Yellow input columns (copied from DC Shipment)
    shipDate,
    sku,
    qty,
    dn,
    remark,
    country,
    forwarder,
    ncuCu,
    // Calculated columns
    keySku,
    statusOk: Boolean(sku && skuId === sku),
    week: getExcelWeekNum(shipDate),
    skuId,
    model,
    modelDes,
    ct,
    fullBoxes,
    oddBoxes,
    boxPerLayer,
    layerPerFullPL,
    boxPerFullPL,
    qtyPerFullPL,
    palletSize,
    totalPallets,
    missingMaster: Boolean(sku && !baseMaster && !jpMaster),
    usedJpFallback: Boolean(country === 'JP' && sku && !jpMaster && baseMaster),
    hasJpSpec: Boolean(country === 'JP' && jpMaster),
  };
}

/**
 * Tách 1 dòng Plan ship thành danh sách số lượng từng pallet:
 * Phần lẻ (Non Full Pallet) đứng TRƯỚC, các pallet chẵn (-) đứng SAU
 * Ví dụ: GA11760-GB Qty 1420, Q'ty/full PL 960 -> [460 (Non Full), 960 (Full)]
 */
export function splitQtyIntoPallets(qty, qtyPerFullPL) {
  const cleanQty = Number(qty) || 0;
  if (cleanQty <= 0) return [];
  const cap = Number(qtyPerFullPL) || 0;
  if (cap <= 0) {
    return [{ qty: cleanQty, isFull: false, layer: 'Non Full Pallet' }];
  }
  const remainder = Math.round((cleanQty % cap) * 1000) / 1000;
  const fullCount = Math.floor(cleanQty / cap);
  const parts = [];
  if (remainder > 0) {
    parts.push({ qty: remainder, isFull: false, layer: 'Non Full Pallet' });
  }
  for (let i = 0; i < fullCount; i += 1) {
    parts.push({ qty: cap, isFull: true, layer: '-' });
  }
  return parts;
}

/**
 * Sinh key định danh ổn định để giữ lại dữ liệu check kho khi tính toán lại
 */
export function buildPalletOverrideKey(planRowId, dn, palletIndex) {
  const cleanDn = normalizeText(dn);
  return cleanDn ? `dn:${cleanDn}#${palletIndex}` : `id:${planRowId}#${palletIndex}`;
}

export const EMPTY_CHECK_FIELDS = () => ({
  checker: '',
  manualRemark: '',
  weight: '',
  palletId: '',
  checkOverpack1: '',
  checkPackingList1: '',
  checkAddressImei1: '',
  checkQtyMatch1: '',
  height1: '',
  length1: '',
  width1: '',
  printLabel: '',
  pasteLabel: '',
  checkOverpack2: '',
  checkPackingList2: '',
  checkAddressImei2: '',
  checkQtyMatch2: '',
  height2: '',
  length2: '',
  width2: '',
});

/**
 * Tính toán các chỉ số hộp cho 1 dòng Check sheet PK
 */
export function computeCheckSheetBoxMetrics(palletQty, ct, boxPerLayer, forwarder) {
  const qty = Number(palletQty) || 0;
  const unitPerBox = Number(ct) || 0;
  const bpl = Number(boxPerLayer) || 0;
  if (qty <= 0 || unitPerBox <= 0) {
    return { filledBoxes: 0, emptyBoxes: 0, totalBoxes: 0 };
  }
  const filledBoxes = Math.ceil(qty / unitPerBox);
  let emptyBoxes = 0;
  if (!isDhlExpress(forwarder) && bpl > 0) {
    emptyBoxes = Math.ceil(filledBoxes / bpl) * bpl - filledBoxes;
  }
  return {
    filledBoxes,
    emptyBoxes,
    totalBoxes: filledBoxes + emptyBoxes,
  };
}

export const PK_REMARK_MAX_LEN = 50;
export const PK_PALLET_QTY_MAX = 1000000;

/**
 * Kiểm tra & chuẩn hóa (trim 2 đầu) dữ liệu khi sửa 2 cột Remark và SL Pallet (O) trên Check sheet PK.
 * Trả về { ok, errors, warnings, value: { remark, palletQty }, isSameAsOriginal }.
 */
export function validateAndNormalizePkEdit(
  rawInput = {},
  { qtyPerFullPL = 0, originalPalletQty = 0, planRemark = '' } = {},
) {
  const errors = {};
  const warnings = {};

  // 1. Remark (tối đa 50 ký tự, cho phép rỗng)
  const remark = trimCollapseText(rawInput.remark);
  if (remark) {
    if (isFormulaInjection(remark)) {
      errors.remark = 'Remark không được bắt đầu bằng =, +, - hoặc @.';
    } else if (remark.length > PK_REMARK_MAX_LEN) {
      errors.remark = `Remark tối đa ${PK_REMARK_MAX_LEN} ký tự (hiện tại ${remark.length} ký tự).`;
    }
  }

  // 2. SL Pallet (O)
  const qtyRaw = String(rawInput.palletQty ?? '')
    .replace(/[\s\u00A0,]+/g, '')
    .trim();
  let palletQty = 0;
  if (!qtyRaw) {
    errors.palletQty = 'Vui lòng nhập SL Pallet (O).';
  } else if (!/^-?\d+(\.\d+)?$/.test(qtyRaw)) {
    errors.palletQty = 'SL Pallet (O) phải là chữ số hợp lệ (VD: 1140).';
  } else {
    const parsed = Number(qtyRaw);
    if (!Number.isFinite(parsed)) {
      errors.palletQty = 'SL Pallet (O) không hợp lệ.';
    } else if (parsed <= 0) {
      errors.palletQty = 'SL Pallet (O) phải lớn hơn 0.';
    } else if (!Number.isInteger(parsed)) {
      errors.palletQty = 'SL Pallet (O) phải là số nguyên (không nhập số thập phân).';
    } else if (parsed > PK_PALLET_QTY_MAX) {
      errors.palletQty = `SL Pallet (O) vượt quá giới hạn tối đa (${PK_PALLET_QTY_MAX.toLocaleString('en-US')}).`;
    } else if (Number(qtyPerFullPL) > 0 && parsed > Number(qtyPerFullPL)) {
      errors.palletQty = `SL Pallet (${parsed.toLocaleString('en-US')}) vượt quá quy cách Full Pallet (${Number(qtyPerFullPL).toLocaleString('en-US')} pcs/PL).`;
    } else {
      palletQty = parsed;
      if (Number(qtyPerFullPL) <= 0) {
        warnings.palletQty = 'SKU chưa có quy cách Master A1 để đối chiếu sức chứa Full Pallet.';
      }
    }
  }

  const isSameAsOriginal =
    Object.keys(errors).length === 0 &&
    palletQty === Number(originalPalletQty) &&
    remark === trimCollapseText(planRemark);

  return {
    ok: Object.keys(errors).length === 0,
    errors,
    warnings,
    value: { remark, palletQty },
    isSameAsOriginal,
  };
}

/**
 * Sinh toàn bộ danh sách dòng Check sheet PK từ Plan ship + Master A1 + manual overrides
 */
export function generateCheckSheetRows(computedPlanRows, a1Map, overridesMap = {}) {
  const out = [];
  let no = 1;

  for (const plan of computedPlanRows) {
    if (!plan.sku && !plan.dn && !plan.qty) continue;
    const parts = splitQtyIntoPallets(plan.qty, plan.qtyPerFullPL);
    if (!parts.length) continue;

    parts.forEach((part, idx) => {
      const overrideKey = buildPalletOverrideKey(plan.id, plan.dn, idx + 1);
      const saved = overridesMap[overrideKey] || {};
      const palletQty =
        saved.palletQtyOverride !== undefined &&
        saved.palletQtyOverride !== '' &&
        saved.palletQtyOverride !== null
          ? parseNumeric(saved.palletQtyOverride, part.qty)
          : part.qty;

      // Công thức L trong Check sheet PK: IF(O < Q'ty/full PL, "Non Full Pallet", "-")
      const layer =
        plan.qtyPerFullPL > 0
          ? palletQty < plan.qtyPerFullPL
            ? 'Non Full Pallet'
            : '-'
          : 'Non Full Pallet';

      const { filledBoxes, emptyBoxes, totalBoxes } = computeCheckSheetBoxMetrics(
        palletQty,
        plan.ct,
        plan.boxPerLayer,
        plan.forwarder,
      );

      out.push({
        id: overrideKey,
        overrideKey,
        planRowId: plan.id,
        no: no++,
        palletIndex: idx + 1,
        palletTotalOfDn: parts.length,
        statusOk: plan.statusOk && !plan.missingMaster,
        missingMaster: plan.missingMaster,
        boxPerLayerJp: plan.boxPerLayer,
        shipDate: plan.shipDate,
        week: plan.week,
        model: plan.model,
        sku: plan.sku,
        keySku: plan.keySku,
        dn: plan.dn,
        country: plan.country,
        ncuCu: plan.ncuCu,
        remark: saved.manualRemark !== undefined ? saved.manualRemark : plan.remark,
        planRemark: plan.remark,
        layer,
        isFullPallet: layer === '-',
        ct: plan.ct,
        forwarder: plan.forwarder,
        palletSize: plan.palletSize,
        qtyPerFullPL: plan.qtyPerFullPL,
        palletQty,
        originalPalletQty: part.qty,
        hasManualRemark: saved.manualRemark !== undefined,
        isQtyOverridden:
          saved.palletQtyOverride !== undefined &&
          saved.palletQtyOverride !== '' &&
          saved.palletQtyOverride !== null &&
          Number(saved.palletQtyOverride) !== Number(part.qty),
        isRowOverridden:
          (saved.palletQtyOverride !== undefined &&
            saved.palletQtyOverride !== '' &&
            saved.palletQtyOverride !== null &&
            Number(saved.palletQtyOverride) !== Number(part.qty)) ||
          saved.manualRemark !== undefined,
        emptyBoxes,
        filledBoxes,
        totalBoxes,
        // Manual warehouse fields (S..AJ)
        ...EMPTY_CHECK_FIELDS(),
        ...saved,
      });
    });
  }

  return out;
}

/**
 * Sinh bảng tổng hợp ma trận Sheet4: Mã hàng x Ngày ship
 */
export function buildSummaryMatrix(pkRows = []) {
  const dateSet = new Set();
  const skuSet = new Set();
  const cellMap = new Map();

  for (const row of pkRows) {
    const sku = normalizeText(row.sku);
    const date = normalizeText(row.shipDate);
    if (!sku || !date) continue;
    skuSet.add(sku);
    dateSet.add(date);
    const k = `${sku}__${date}`;
    cellMap.set(k, (cellMap.get(k) || 0) + (Number(row.palletQty) || 0));
  }

  const dates = [...dateSet].sort();
  const skus = [...skuSet].sort();

  const colTotals = {};
  for (const d of dates) colTotals[d] = 0;

  let grandTotal = 0;
  const rows = skus.map((sku) => {
    const values = {};
    let rowTotal = 0;
    for (const d of dates) {
      const val = cellMap.get(`${sku}__${d}`) || 0;
      values[d] = val;
      rowTotal += val;
      colTotals[d] += val;
    }
    grandTotal += rowTotal;
    return { sku, values, rowTotal };
  });

  return { dates, rows, colTotals, grandTotal };
}

/**
 * Lấy giá trị primitive từ ô ExcelJS / SheetJS
 */
function unwrapCellValue(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) return val;
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return val.result;
    }
    if (Array.isArray(val.richText)) {
      return val.richText.map((t) => t.text || '').join('');
    }
    if ('text' in val && val.text !== undefined) return val.text;
    return '';
  }
  return val;
}

/**
 * Chuẩn hóa tiêu đề cột để so khớp linh hoạt
 */
function normHeader(raw) {
  return String(raw ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function findSheetByNames(sheetNames, patterns) {
  const normalized = sheetNames.map((name) => ({
    name,
    norm: normHeader(name),
  }));
  for (const p of patterns) {
    const exact = normalized.find((s) => s.norm === p);
    if (exact) return exact.name;
  }
  for (const p of patterns) {
    const partial = normalized.find((s) => s.norm.includes(p));
    if (partial) return partial.name;
  }
  return null;
}

function parseA1Worksheet(ws) {
  const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
  let headerIdx = -1;
  for (let i = 0; i < Math.min(grid.length, 10); i++) {
    const rowNorm = grid[i].map(normHeader);
    if (rowNorm.includes('sku') && (rowNorm.includes('ct') || rowNorm.includes('model'))) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx === -1) headerIdx = 1;
  const header = (grid[headerIdx] || []).map(normHeader);

  const colIdx = (cands, fallback) => {
    for (const c of cands) {
      const i = header.findIndex((h) => h === c || h.includes(c));
      if (i !== -1) return i;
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
  const seen = new Set();
  const duplicates = [];

  for (let r = headerIdx + 1; r < grid.length; r++) {
    const line = grid[r];
    if (!line) continue;
    const sku = normalizeText(unwrapCellValue(line[cSku]));
    if (!sku) continue;
    const key = normalizeSkuKey(sku);
    if (seen.has(key)) {
      duplicates.push({ sku, rowNumber: r + 1 });
      continue;
    }
    seen.add(key);

    const ct = parseNumeric(unwrapCellValue(line[cCt]), 0);
    const boxPerLayer = parseNumeric(unwrapCellValue(line[cBoxLayer]), 0);
    const layerPerPallet = parseNumeric(unwrapCellValue(line[cLayerPl]), 0);

    rows.push({
      id: createRowId('a1'),
      tt: rows.length + 1,
      model: normalizeText(unwrapCellValue(line[cModel])),
      sku,
      ct,
      boxPerLayer,
      layerPerPallet,
      boxSize: normalizeText(unwrapCellValue(line[cBoxSize])),
      palletSize: normalizeText(unwrapCellValue(line[cPalletSize])),
      emptyBoxDim: normalizeText(unwrapCellValue(line[cEmptyBox])),
      lidDim: normalizeText(unwrapCellValue(line[cLid])),
      sleeveDim: normalizeText(unwrapCellValue(line[cSleeve])),
      cornerTop1Dim: normalizeText(unwrapCellValue(line[cCornerTop1])),
      cornerTop2Dim: normalizeText(unwrapCellValue(line[cCornerTop2])),
      cornerSideDim: normalizeText(unwrapCellValue(line[cCornerSide])),
    });
  }

  return { rows, duplicates };
}

/**
 * Đọc bảng Plan ship từ sheet bất kỳ (tự động nhận diện cột vàng DC Shipment hoặc form chuẩn Plan ship)
 */
function detectPlanShipColumns(headerRow) {
  const norms = headerRow.map(normHeader);
  const findCol = (patterns) => {
    for (const p of patterns) {
      const idx = norms.findIndex((h) => h === p);
      if (idx !== -1) return idx;
    }
    for (const p of patterns) {
      const idx = norms.findIndex((h) => h && h.includes(p));
      if (idx !== -1) return idx;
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
    dn: findCol(['dn', 'dncode', 'dnno', 'dnn', 'deliverynote', 'deliveryno', 'sodon']),
    remark: findCol(['remark', 'ghichu', 'note', 'batch', 'lot']),
    country: findCol(['country', 'thitruong', 'market', 'destination', 'dest']),
    forwarder: findCol(['fowarder', 'forwarder', 'carrier', 'fwdr', 'nhavanchuyen']),
    ncuCu: findCol(['ncucu', 'cuncu', 'type', 'producttype', 'loaihang', 'kindncu']),
  };
}

function parsePlanRowsFromGrid(grid) {
  let headerIdx = -1;
  let cols = null;
  let bestScore = 0;

  for (let i = 0; i < Math.min(grid.length, 20); i++) {
    const candidate = detectPlanShipColumns(grid[i] || []);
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
    return { rows: [], detectedHeaderRow: -1, detectedCols: null };
  }

  // Hỗ trợ ô tiêu đề gộp dọc 2 dòng (VD: V1:V2 chứa "NCU/CU" nằm ở dòng headerIdx - 1)
  if (cols.ncuCu === -1 && headerIdx > 0) {
    const aboveCols = detectPlanShipColumns(grid[headerIdx - 1] || []);
    if (aboveCols.ncuCu !== -1) {
      cols.ncuCu = aboveCols.ncuCu;
    }
  }

  const rows = [];
  for (let r = headerIdx + 1; r < grid.length; r++) {
    const line = grid[r];
    if (!line || line.every((c) => c === '' || c === null || c === undefined)) continue;

    const sku = cols.sku !== -1 ? normalizeText(unwrapCellValue(line[cols.sku])) : '';
    const dn = cols.dn !== -1 ? normalizeText(unwrapCellValue(line[cols.dn])) : '';
    const qtyRaw = cols.qty !== -1 ? unwrapCellValue(line[cols.qty]) : '';
    const qty = parseNumeric(qtyRaw, 0);

    // Bỏ qua dòng tổng/header rác
    if (!sku && !dn && qty <= 0) continue;
    if (normHeader(sku) === 'total' || normHeader(sku) === 'tong') continue;

    rows.push({
      id: createRowId('ps'),
      shipDate:
        cols.shipDate !== -1 ? parseFlexibleDate(unwrapCellValue(line[cols.shipDate])) : '',
      sku,
      qty,
      dn,
      remark: cols.remark !== -1 ? normalizeText(unwrapCellValue(line[cols.remark])) : '',
      country:
        cols.country !== -1
          ? normalizeText(unwrapCellValue(line[cols.country])).toUpperCase()
          : '',
      forwarder:
        cols.forwarder !== -1 ? normalizeText(unwrapCellValue(line[cols.forwarder])) : '',
      ncuCu:
        cols.ncuCu !== -1
          ? normalizeText(unwrapCellValue(line[cols.ncuCu])).toUpperCase()
          : '',
    });
  }

  return { rows, detectedHeaderRow: headerIdx + 1, detectedCols: cols };
}

/**
 * Đọc dữ liệu check tay (cột A, K, S..AJ) từ sheet Check sheet PK nếu có trong file Excel upload
 */
function parseCheckSheetOverrides(ws) {
  const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
  let headerIdx = -1;
  for (let i = 0; i < Math.min(grid.length, 15); i++) {
    const norms = (grid[i] || []).map(normHeader);
    if (norms.some((n) => n.includes('dn')) && norms.some((n) => n.includes('nguoikiemtra'))) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx === -1) return {};

  const overrides = {};
  const dnCounter = {};
  for (let r = headerIdx + 1; r < grid.length; r++) {
    const line = grid[r];
    if (!line) continue;
    const dn = normalizeText(unwrapCellValue(line[7])); // H
    const qtyVal = unwrapCellValue(line[14]); // O
    if (!dn || qtyVal === '' || qtyVal === null || qtyVal === undefined) continue;

    dnCounter[dn] = (dnCounter[dn] || 0) + 1;
    const key = `dn:${dn}#${dnCounter[dn]}`;

    const checker = normalizeText(unwrapCellValue(line[0]));
    const manualRemark = normalizeText(unwrapCellValue(line[10]));
    const weight = normalizeText(unwrapCellValue(line[18]));
    const palletId = normalizeText(unwrapCellValue(line[19]));
    const checkOverpack1 = normalizeText(unwrapCellValue(line[20]));
    const checkPackingList1 = normalizeText(unwrapCellValue(line[21]));
    const checkAddressImei1 = normalizeText(unwrapCellValue(line[22]));
    const checkQtyMatch1 = normalizeText(unwrapCellValue(line[23]));
    const height1 = normalizeText(unwrapCellValue(line[24]));
    const length1 = normalizeText(unwrapCellValue(line[25]));
    const width1 = normalizeText(unwrapCellValue(line[26]));
    const printLabel = normalizeText(unwrapCellValue(line[27]));
    const pasteLabel = normalizeText(unwrapCellValue(line[28]));
    const checkOverpack2 = normalizeText(unwrapCellValue(line[29]));
    const checkPackingList2 = normalizeText(unwrapCellValue(line[30]));
    const checkAddressImei2 = normalizeText(unwrapCellValue(line[31]));
    const checkQtyMatch2 = normalizeText(unwrapCellValue(line[32]));
    const height2 = normalizeText(unwrapCellValue(line[33]));
    const length2 = normalizeText(unwrapCellValue(line[34]));
    const width2 = normalizeText(unwrapCellValue(line[35]));

    const hasAnyManual =
      checker ||
      manualRemark ||
      weight ||
      palletId ||
      checkOverpack1 ||
      checkPackingList1 ||
      checkAddressImei1 ||
      checkQtyMatch1 ||
      height1 ||
      length1 ||
      width1 ||
      printLabel ||
      pasteLabel ||
      checkOverpack2 ||
      checkPackingList2 ||
      checkAddressImei2 ||
      checkQtyMatch2 ||
      height2 ||
      length2 ||
      width2;

    if (hasAnyManual) {
      overrides[key] = {
        checker,
        manualRemark: manualRemark || undefined,
        weight,
        palletId,
        checkOverpack1,
        checkPackingList1,
        checkAddressImei1,
        checkQtyMatch1,
        height1,
        length1,
        width1,
        printLabel,
        pasteLabel,
        checkOverpack2,
        checkPackingList2,
        checkAddressImei2,
        checkQtyMatch2,
        height2,
        length2,
        width2,
      };
    }
  }

  return overrides;
}

/**
 * Import file Excel Order Packing đầy đủ (hoặc file Shipment lẻ của DC)
 */
export function parseOrderPackingFile(arrayBuffer, fileName = '') {
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: false });
  const sheetNames = wb.SheetNames || [];

  const a1SheetName = findSheetByNames(sheetNames, ['a1', 'master', 'quycach']);
  const planSheetName = findSheetByNames(sheetNames, [
    'planship',
    'shippingplan',
    'shipment',
    'plan',
  ]);
  const pkSheetName = findSheetByNames(sheetNames, ['checksheetpk', 'checksheet', 'packing']);

  let a1Result = null;
  if (a1SheetName) {
    a1Result = parseA1Worksheet(wb.Sheets[a1SheetName]);
  }

  let planResult = { rows: [], detectedHeaderRow: -1, detectedCols: null };
  let usedPlanSheet = planSheetName || '';

  if (planSheetName) {
    const grid = XLSX.utils.sheet_to_json(wb.Sheets[planSheetName], {
      header: 1,
      raw: true,
      defval: '',
    });
    planResult = parsePlanRowsFromGrid(grid);
  } else {
    // Fallback: tìm sheet đầu tiên khớp cột Plan ship / DC Shipment
    for (const name of sheetNames) {
      if (name === a1SheetName || name === pkSheetName) continue;
      const grid = XLSX.utils.sheet_to_json(wb.Sheets[name], {
        header: 1,
        raw: true,
        defval: '',
      });
      const res = parsePlanRowsFromGrid(grid);
      if (res.rows.length > 0) {
        planResult = res;
        usedPlanSheet = name;
        break;
      }
    }
  }

  let overrides = {};
  if (pkSheetName) {
    overrides = parseCheckSheetOverrides(wb.Sheets[pkSheetName]);
  }

  return {
    fileName,
    sheetNames,
    a1SheetName,
    planSheetName: usedPlanSheet,
    pkSheetName,
    a1Rows: a1Result?.rows || null,
    a1Duplicates: a1Result?.duplicates || [],
    planRows: planResult.rows,
    detectedHeaderRow: planResult.detectedHeaderRow,
    overrides,
    isFullWorkbook: Boolean(a1SheetName && planSheetName),
  };
}

/**
 * Tính khoảng ngày Thứ 2 -> Chủ nhật của tuần sau (dùng để tự chọn ngày mặc định)
 * VD: hôm nay 2026-12-30 (Thứ 4) -> tuần sau: 2027-01-04 .. 2027-01-10 (khớp 5, 7, 8, 9/01)
 */
export function getNextWeekRange(refDate = new Date()) {
  const base = new Date(
    refDate.getFullYear(),
    refDate.getMonth(),
    refDate.getDate(),
  );
  // 0 = Sun, 1 = Mon ... 6 = Sat -> days until next Monday
  const day = base.getDay();
  const daysToNextMon = day === 0 ? 1 : 8 - day;
  const start = new Date(base);
  start.setDate(base.getDate() + daysToNextMon);
  const end = new Date(start);
  end.setDate(start.getDate() + 6);

  const toIso = (d) =>
    `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  return { start: toIso(start), end: toIso(end) };
}

export const MAPPING_FIELDS = [
  { key: 'shipDate', label: 'Ship date', required: true, defaultHint: 'Ship Date' },
  { key: 'sku', label: 'Mã hàng', required: true, defaultHint: 'GPN' },
  { key: 'qty', label: "Q'ty", required: true, defaultHint: 'SHIPPING QTY' },
  { key: 'dn', label: 'DN', required: true, defaultHint: 'DN' },
  { key: 'remark', label: 'REMARK', required: false, defaultHint: 'SW' },
  { key: 'country', label: 'Country', required: false, defaultHint: 'Destination country' },
  { key: 'forwarder', label: 'Fowarder', required: false, defaultHint: 'Fowarder' },
  { key: 'ncuCu', label: 'NCU/CU', required: false, defaultHint: 'CU/NCU' },
];

export const DEFAULT_COLUMN_MAPPING = {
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
    sheetName: 'Check sheet PK',
    minDataRow: 6,
    dn: 'H',
    palletQty: 'O',
  },
};

export function normalizeColumnLetter(val) {
  const cleaned = String(val ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z]/g, '');
  return /^[A-Z]{1,3}$/.test(cleaned) ? cleaned : '';
}

export function columnLetterToIndex(letter) {
  const norm = normalizeColumnLetter(letter);
  if (!norm) return -1;
  let num = 0;
  for (let i = 0; i < norm.length; i++) {
    num = num * 26 + (norm.charCodeAt(i) - 64);
  }
  return num; // 1-indexed
}

export function parseAliasList(raw) {
  if (Array.isArray(raw)) {
    return raw.map((s) => String(s ?? '').trim()).filter(Boolean);
  }
  return String(raw ?? '')
    .split(/[,;|\n]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

export function getPrimaryAliasLabel(raw) {
  const list = parseAliasList(raw);
  return list[0] || '';
}

export function normalizeColumnMapping(input) {
  const src = input && typeof input === 'object' ? input : {};
  const dcIn = src.dcSource && typeof src.dcSource === 'object' ? src.dcSource : {};
  const planIn = src.planDest && typeof src.planDest === 'object' ? src.planDest : {};
  const pkIn = src.pkDest && typeof src.pkDest === 'object' ? src.pkDest : {};

  const dcSource = {};
  const planDest = {
    minDataRow: Math.max(
      2,
      parseInt(planIn.minDataRow, 10) || DEFAULT_COLUMN_MAPPING.planDest.minDataRow,
    ),
  };

  for (const field of MAPPING_FIELDS) {
    const rawAlias = dcIn[field.key];
    dcSource[field.key] =
      rawAlias !== undefined && rawAlias !== null && String(rawAlias).trim() !== ''
        ? Array.isArray(rawAlias)
          ? rawAlias.join(', ')
          : String(rawAlias).trim()
        : DEFAULT_COLUMN_MAPPING.dcSource[field.key];

    const col = normalizeColumnLetter(planIn[field.key]);
    planDest[field.key] = col || DEFAULT_COLUMN_MAPPING.planDest[field.key];
  }

  const pkDest = {
    sheetName:
      String(pkIn.sheetName ?? '').trim() || DEFAULT_COLUMN_MAPPING.pkDest.sheetName,
    minDataRow: Math.max(
      2,
      parseInt(pkIn.minDataRow, 10) || DEFAULT_COLUMN_MAPPING.pkDest.minDataRow,
    ),
    dn: normalizeColumnLetter(pkIn.dn) || DEFAULT_COLUMN_MAPPING.pkDest.dn,
    palletQty:
      normalizeColumnLetter(pkIn.palletQty) ||
      DEFAULT_COLUMN_MAPPING.pkDest.palletQty,
  };

  return { dcSource, planDest, pkDest };
}

/**
 * Đọc file Shipment do DC gửi (.xlsm/.xlsx/.xls) theo mapping linh hoạt:
 * mặc định theo DEFAULT_COLUMN_MAPPING, có thể tùy biến & lưu trên Google Sheets (_AppConfig).
 */
/**
 * Thu gọn vùng !ref của worksheet về đúng biên dữ liệu thực tế (tránh các file DC bị
 * định dạng tràn sang cột XEW = 16,377 cột rỗng khiến sheet_to_json cấp phát hàng chục triệu ô).
 */
function trimWorksheetRef(ws) {
  if (!ws || typeof ws !== 'object') return ws;
  let minR = Infinity;
  let minC = Infinity;
  let maxR = -1;
  let maxC = -1;
  const keys = Object.keys(ws);
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    if (k.charCodeAt(0) === 33) continue; // skip '!' meta keys
    const cell = ws[k];
    if (!cell || cell.v === undefined || cell.v === null || cell.v === '') continue;
    const pos = XLSX.utils.decode_cell(k);
    if (pos.r < minR) minR = pos.r;
    if (pos.c < minC) minC = pos.c;
    if (pos.r > maxR) maxR = pos.r;
    if (pos.c > maxC) maxC = pos.c;
  }
  if (maxR >= 0 && maxC >= 0) {
    ws['!ref'] = XLSX.utils.encode_range({
      s: { r: minR, c: minC },
      e: { r: maxR, c: maxC },
    });
  }
  return ws;
}

export function parseDcShipmentFile(arrayBuffer, fileName = '', columnMapping = null) {
  const mapping = normalizeColumnMapping(columnMapping);
  // Bước 1: Chỉ đọc danh sách tên sheet (nhanh hơn ~18 lần với file .xlsm nhiều sheet!)
  const metaWb = XLSX.read(arrayBuffer, { type: 'array', bookSheets: true });
  const sheetNames = metaWb.SheetNames || [];
  if (sheetNames.length === 0) {
    throw new Error('File Excel không có sheet dữ liệu nào.');
  }

  const preferredSheet =
    findSheetByNames(sheetNames, ['shippingplan', 'shipmentplan', 'shipment']) ||
    sheetNames[0];

  const cleanNorm = (val) =>
    String(val ?? '')
      .replace(/\r?\n/g, ' ')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9]/g, '');

  const findByAliases = (norms, rawAliasStr) => {
    const aliases = parseAliasList(rawAliasStr).map(cleanNorm).filter(Boolean);
    for (const a of aliases) {
      const idx = norms.findIndex((h) => h === a);
      if (idx !== -1) return idx;
    }
    for (const a of aliases) {
      // Chỉ cho phép khớp chuỗi con với alias đủ dài (>= 5 ký tự) để tránh 'qty'/'sku'/'date'
      // khớp nhầm sang các cột phụ như 'GPS qty', 'SKU Type', 'PO date', 'MY_CUSTOM_QTY_COL'
      if (a.length < 5) continue;
      const idx = norms.findIndex((h) => h && h.includes(a));
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const detectHeadersOnSheet = (sheetName) => {
    // Bỏ qua formula/style/HTML/format/VBA và chỉ đọc đúng 1 sheet -> cực nhanh & nhẹ RAM
    const wbOne = XLSX.read(arrayBuffer, {
      type: 'array',
      sheets: [sheetName],
      cellDates: false,
      cellFormula: false,
      cellHTML: false,
      cellStyles: false,
      cellText: false,
      cellNF: false,
      bookVBA: false,
    });
    const wsOne = trimWorksheetRef(wbOne.Sheets[sheetName]);
    if (!wsOne) return null;
    const g = XLSX.utils.sheet_to_json(wsOne, {
      header: 1,
      raw: true,
      defval: '',
    });

    let hIdx = -1;
    let foundCols = null;
    let bestScore = 0;

    for (let i = 0; i < Math.min(g.length, 25); i++) {
      const norms = (g[i] || []).map(cleanNorm);
      const candidate = {
        shipDate: findByAliases(norms, mapping.dcSource.shipDate),
        sku: findByAliases(norms, mapping.dcSource.sku),
        qty: findByAliases(norms, mapping.dcSource.qty),
        dn: findByAliases(norms, mapping.dcSource.dn),
        remark: findByAliases(norms, mapping.dcSource.remark),
        country: findByAliases(norms, mapping.dcSource.country),
        forwarder: findByAliases(norms, mapping.dcSource.forwarder),
        ncuCu: findByAliases(norms, mapping.dcSource.ncuCu),
      };

      const score =
        (candidate.sku !== -1 ? 4 : 0) +
        (candidate.qty !== -1 ? 4 : 0) +
        (candidate.shipDate !== -1 ? 3 : 0) +
        (candidate.dn !== -1 ? 2 : 0) +
        (candidate.remark !== -1 ? 2 : 0) +
        (candidate.country !== -1 ? 1 : 0) +
        (candidate.forwarder !== -1 ? 1 : 0) +
        (candidate.ncuCu !== -1 ? 1 : 0);

      if (score > bestScore && score >= 6) {
        bestScore = score;
        hIdx = i;
        foundCols = candidate;
      }
    }

    if (hIdx === -1 || !foundCols) return null;
    return { sheetName, grid: g, headerIdx: hIdx, cols: foundCols };
  };

  // Thử sheet ưu tiên trước; nếu người dùng đổi tên sheet trong file nhiều tab thì tự quét các sheet còn lại
  let detected = detectHeadersOnSheet(preferredSheet);
  if (!detected && sheetNames.length > 1) {
    for (const candidateName of sheetNames) {
      if (candidateName === preferredSheet) continue;
      const alt = detectHeadersOnSheet(candidateName);
      if (alt) {
        detected = alt;
        break;
      }
    }
  }

  if (!detected) {
    throw new Error(
      `Không nhận diện được dòng tiêu đề cột DC Shipment (đang tìm: ${getPrimaryAliasLabel(mapping.dcSource.sku)}, ${getPrimaryAliasLabel(mapping.dcSource.qty)}, ${getPrimaryAliasLabel(mapping.dcSource.shipDate)}) trong sheet "${preferredSheet}". Hãy bấm "Tùy chỉnh cột" để cập nhật mapping.`,
    );
  }

  const { sheetName: usedSheetName, grid, headerIdx, cols } = detected;
  const missingReq = MAPPING_FIELDS.filter((f) => f.required && cols[f.key] === -1);
  if (missingReq.length > 0) {
    const missingDesc = missingReq
      .map((f) => `${f.label} (đang tìm: ${getPrimaryAliasLabel(mapping.dcSource[f.key])})`)
      .join(', ');
    throw new Error(
      `Thiếu cột bắt buộc trong sheet "${usedSheetName}": ${missingDesc}. Hãy bấm "Tùy chỉnh cột" để cập nhật tên cột khớp với file DC.`,
    );
  }

  const headerCells = grid[headerIdx] || [];
  const detectedHeaders = headerCells
    .map((raw, idx) => ({
      col: XLSX.utils.encode_col(idx),
      label: String(raw ?? '').replace(/\r?\n/g, ' ').trim(),
    }))
    .filter((h) => h.label.length > 0);

  const mappedHeaders = {};
  const mappedColumns = {};
  for (const field of MAPPING_FIELDS) {
    const idx = cols[field.key];
    mappedColumns[field.key] = idx >= 0 ? XLSX.utils.encode_col(idx) : '';
    mappedHeaders[field.key] =
      idx >= 0
        ? String(headerCells[idx] ?? '').replace(/\r?\n/g, ' ').trim()
        : '';
  }

  const rows = [];
  const dateMap = new Map();

  for (let r = headerIdx + 1; r < grid.length; r++) {
    const line = grid[r];
    if (!line) continue;

    const sku = cols.sku !== -1 ? normalizeText(unwrapCellValue(line[cols.sku])) : '';
    const qty = cols.qty !== -1 ? parseNumeric(unwrapCellValue(line[cols.qty]), 0) : 0;
    const shipDate =
      cols.shipDate !== -1 ? parseFlexibleDate(unwrapCellValue(line[cols.shipDate])) : '';
    if (!sku || qty <= 0) continue;

    const skuNorm = cleanNorm(sku);
    if (skuNorm === 'total' || skuNorm === 'tong') continue;

    const dnRaw = cols.dn !== -1 ? unwrapCellValue(line[cols.dn]) : '';
    const dn = dnRaw === 0 || dnRaw === '0' ? '' : normalizeText(dnRaw);

    const remarkRaw =
      cols.remark !== -1 ? unwrapCellValue(line[cols.remark]) : '';
    const remark = remarkRaw === 0 || remarkRaw === '0' ? '' : normalizeText(remarkRaw);

    const countryRaw =
      cols.country !== -1 ? unwrapCellValue(line[cols.country]) : '';
    const countryStr = normalizeText(countryRaw).toUpperCase();
    const country = countryStr === '0' ? '' : countryStr;

    const forwarderRaw =
      cols.forwarder !== -1 ? unwrapCellValue(line[cols.forwarder]) : '';
    const forwarderStr = normalizeText(forwarderRaw);
    const forwarder = forwarderStr === '0' ? '' : forwarderStr;

    const ncuCuRaw =
      cols.ncuCu !== -1 ? unwrapCellValue(line[cols.ncuCu]) : '';
    const ncuCuStr = normalizeText(ncuCuRaw).toUpperCase();
    const ncuCu = ncuCuStr === '0' ? '' : ncuCuStr;

    const rec = {
      id: createRowId('dc'),
      sourceFile: fileName,
      sourceRow: r + 1,
      shipDate,
      sku,
      qty,
      dn,
      remark,
      country,
      forwarder,
      ncuCu,
    };
    rows.push(rec);

    if (shipDate) {
      if (!dateMap.has(shipDate)) {
        dateMap.set(shipDate, {
          date: shipDate,
          week: getExcelWeekNum(shipDate),
          rowCount: 0,
          totalQty: 0,
          missingDnCount: 0,
          forwarders: new Set(),
        });
      }
      const stat = dateMap.get(shipDate);
      stat.rowCount += 1;
      stat.totalQty += qty;
      if (!dn) stat.missingDnCount += 1;
      if (forwarder) stat.forwarders.add(forwarder);
    }
  }

  const dateSummaries = [...dateMap.values()]
    .map((s) => ({
      ...s,
      forwarders: [...s.forwarders].sort(),
    }))
    .sort((a, b) => a.date.localeCompare(b.date));

  return {
    fileName,
    sheetName: usedSheetName,
    headerRow: headerIdx + 1,
    rows,
    dateSummaries,
    detectedHeaders,
    mappedColumns,
    mappedHeaders,
  };
}

/**
 * Style helpers cho ExcelJS export
 */
const THIN_BORDER = {
  top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
};

const HEADER_BORDER = {
  top: { style: 'thin', color: { argb: 'FF64748B' } },
  left: { style: 'thin', color: { argb: 'FF64748B' } },
  bottom: { style: 'medium', color: { argb: 'FF475569' } },
  right: { style: 'thin', color: { argb: 'FF64748B' } },
};

function toExcelDate(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return iso || '';
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}

/**
 * Xuất workbook Excel chuẩn gồm: A1, Plan ship, Check sheet PK, Sheet4 (Tổng hợp)
 */
export async function exportOrderPackingWorkbook({
  a1Rows = [],
  planRows = [],
  pkRows = [],
  matrix = { dates: [], rows: [], colTotals: {}, grandTotal: 0 },
  projectName = 'CGY4- P26',
  includeSheets = { a1: true, planShip: true, checkSheet: true, summary: true },
  fileName,
}) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'SHIPPING G-E1 WH — Order Packing';
  wb.created = new Date();

  // ---------------- 1. Sheet A1 ----------------
  if (includeSheets.a1) {
    const ws = wb.addWorksheet('A1', { views: [{ state: 'frozen', ySplit: 2 }] });
    const headers = [
      'TT',
      'Model',
      'SKU',
      'CT',
      'Box/layer',
      'Layer/pallet',
      'Box/PL',
      "Q'ty/pallet",
      'Box size',
      '',
      'Pallet size',
      'Thùng trống',
      'Nắp',
      'Quây',
      'Nẹp góc trên 2',
      'Nẹp góc trên 2',
      'Nẹp góc cạnh 4',
    ];
    const widths = [6, 10, 18, 8, 11, 13, 10, 12, 16, 4, 22, 18, 18, 22, 15, 15, 15];
    widths.forEach((w, idx) => {
      ws.getColumn(idx + 1).width = w;
    });

    const hr = ws.getRow(2);
    hr.height = 28;
    headers.forEach((text, i) => {
      const c = hr.getCell(i + 1);
      c.value = text;
      c.font = { bold: true, size: 10, color: { argb: 'FF1E293B' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8CBAD' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = HEADER_BORDER;
    });

    a1Rows.forEach((row, idx) => {
      const rIdx = idx + 3;
      const r = ws.getRow(rIdx);
      const boxPerPl = (Number(row.boxPerLayer) || 0) * (Number(row.layerPerPallet) || 0);
      const qtyPerPl = boxPerPl * (Number(row.ct) || 0);
      const vals = [
        idx + 1,
        row.model || '',
        row.sku || '',
        Number(row.ct) || 0,
        Number(row.boxPerLayer) || 0,
        Number(row.layerPerPallet) || 0,
        { formula: `E${rIdx}*F${rIdx}`, result: boxPerPl },
        { formula: `D${rIdx}*G${rIdx}`, result: qtyPerPl },
        row.boxSize || '',
        '',
        row.palletSize || '',
        row.emptyBoxDim || '',
        row.lidDim || '',
        row.sleeveDim || '',
        row.cornerTop1Dim || '',
        row.cornerTop2Dim || '',
        row.cornerSideDim || '',
      ];
      vals.forEach((v, ci) => {
        const cell = r.getCell(ci + 1);
        cell.value = v;
        cell.font = { size: 10 };
        cell.border = THIN_BORDER;
        if (ci === 0 || (ci >= 3 && ci <= 7)) {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        } else {
          cell.alignment = { horizontal: 'left', vertical: 'middle' };
        }
      });
    });
    ws.autoFilter = `A2:Q${Math.max(2, a1Rows.length + 2)}`;
  }

  // ---------------- 2. Sheet Plan ship ----------------
  if (includeSheets.planShip) {
    const ws = wb.addWorksheet('Plan ship', { views: [{ state: 'frozen', ySplit: 2 }] });
    const widths = [
      18, 9, 8, 12, 16, 9, 12, 16, 11, 13, 20, 9, 15, 8, 10, 10, 9, 10, 10, 11, 22, 10,
    ];
    widths.forEach((w, i) => {
      ws.getColumn(i + 1).width = w;
    });

    // Row 1 banner
    const totalQty = planRows.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    ws.getCell('B1').value = 'Chỉ nhập vào cột bôi màu vàng';
    ws.getCell('B1').font = { italic: true, color: { argb: 'FFB45309' }, size: 10 };
    ws.getCell('I1').value = {
      formula: `SUBTOTAL(9,I3:I${Math.max(3, planRows.length + 2)})`,
      result: totalQty,
    };
    ws.getCell('I1').font = { bold: true, size: 11 };
    ws.getCell('I1').numFmt = '#,##0';
    ws.getCell('Q1').value = 'Master packing information';
    ws.mergeCells('Q1:U1');
    ws.getCell('Q1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF43DDD9' } };
    ws.getCell('Q1').font = { bold: true, size: 10 };
    ws.getCell('Q1').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getCell('V1').value = 'NCU/CU';
    ws.getCell('V1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFCC' } };
    ws.getCell('V1').font = { bold: true, size: 10 };
    ws.getCell('V1').alignment = { horizontal: 'center', vertical: 'middle' };

    const headers = [
      'Key SKU',
      'STATUS',
      'Week',
      'Ship date',
      'SKU ID',
      'Model',
      'Model+Des',
      'Mã hàng',
      "Q'ty/\nsố lượng",
      'DN',
      'REMARK',
      'Country',
      'Fowarder',
      'Kind',
      'Số Box\nchẵn',
      'Số Box\nlẻ',
      'Box\n/layer',
      'Layer\n/full PL',
      'Box\n/full PL',
      "Q'ty\n/full PL",
      'Pallet size',
      'NCU/CU',
    ];
    const yellowCols = new Set([3, 7, 8, 9, 10, 11, 12, 21]); // 0-indexed: D,H,I,J,K,L,M,V
    const hr = ws.getRow(2);
    hr.height = 30;
    headers.forEach((h, i) => {
      const c = hr.getCell(i + 1);
      c.value = h;
      c.font = { bold: true, size: 9.5, color: { argb: 'FF1E293B' } };
      c.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: yellowCols.has(i) ? 'FFFFFFCC' : 'FFE2E8F0' },
      };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = HEADER_BORDER;
    });

    planRows.forEach((row, idx) => {
      const rIdx = idx + 3;
      const r = ws.getRow(rIdx);
      const vals = [
        { formula: `IF(L${rIdx}="JP",E${rIdx}&"-JP",E${rIdx})`, result: row.keySku },
        { formula: `E${rIdx}=H${rIdx}`, result: row.statusOk },
        { formula: `IF(D${rIdx}="","","W"&WEEKNUM(D${rIdx},2))`, result: row.week },
        toExcelDate(row.shipDate),
        { formula: `H${rIdx}`, result: row.skuId },
        { formula: `IFERROR(INDEX('A1'!B:B,MATCH(E${rIdx},'A1'!C:C,0)),"-")`, result: row.model || '-' },
        { formula: `F${rIdx}&"-"&RIGHT(E${rIdx},2)`, result: row.modelDes },
        row.sku,
        Number(row.qty) || 0,
        row.dn,
        row.remark,
        row.country,
        row.forwarder,
        { formula: `IFERROR(VLOOKUP(E${rIdx},'A1'!C:Q,2,0),"-")`, result: row.ct || '-' },
        { formula: `IFERROR(ROUNDDOWN(I${rIdx}/N${rIdx},0),"")`, result: row.fullBoxes },
        { formula: `IFERROR(ROUNDUP(I${rIdx}/N${rIdx},0)-O${rIdx},0)`, result: row.oddBoxes },
        { formula: `IFERROR(VLOOKUP(A${rIdx},'A1'!C:Q,3,0),IFERROR(VLOOKUP(E${rIdx},'A1'!C:Q,3,0),"-"))`, result: row.boxPerLayer || '-' },
        { formula: `IFERROR(VLOOKUP(A${rIdx},'A1'!C:Q,4,0),IFERROR(VLOOKUP(E${rIdx},'A1'!C:Q,4,0),"-"))`, result: row.layerPerFullPL || '-' },
        { formula: `IFERROR(R${rIdx}*Q${rIdx},"-")`, result: row.boxPerFullPL || '-' },
        { formula: `IFERROR(S${rIdx}*N${rIdx},"-")`, result: row.qtyPerFullPL || '-' },
        { formula: `IFERROR(INDEX('A1'!K:K,MATCH(A${rIdx},'A1'!C:C,0)),IFERROR(INDEX('A1'!K:K,MATCH(E${rIdx},'A1'!C:C,0)),""))`, result: row.palletSize || '' },
        row.ncuCu,
      ];

      vals.forEach((v, ci) => {
        const cell = r.getCell(ci + 1);
        cell.value = v;
        cell.font = { size: 9.5 };
        cell.border = THIN_BORDER;
        if (yellowCols.has(ci)) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFDE7' } };
        }
        if (ci === 3 && row.shipDate) cell.numFmt = 'mm/dd/yyyy';
        if (ci === 8 || ci === 19) cell.numFmt = '#,##0';
        cell.alignment = {
          horizontal: ci === 0 || ci === 4 || ci === 7 || ci === 10 || ci === 20 ? 'left' : 'center',
          vertical: 'middle',
        };
      });
    });

    ws.autoFilter = `A2:V${Math.max(2, planRows.length + 2)}`;
  }

  // ---------------- 3. Sheet Check sheet PK ----------------
  if (includeSheets.checkSheet) {
    const ws = wb.addWorksheet('Check sheet PK', {
      views: [{ state: 'frozen', ySplit: 5, xSplit: 8 }],
    });
    const widths = [
      11, 9, 10, 6, 12, 8, 16, 13, 10, 9, 18, 15, 7, 14, 13, 10, 11, 11, 11, 16,
      13, 12, 14, 14, 9, 9, 9, 9, 9, 13, 12, 14, 14, 9, 9, 9,
    ];
    widths.forEach((w, i) => {
      ws.getColumn(i + 1).width = w;
    });

    ws.getCell('AE1').value = '机密等级：一般';
    ws.getCell('AE1').font = { size: 9, color: { argb: 'FF64748B' } };
    ws.getCell('D3').value = `Project﹕____${projectName}___`;
    ws.getCell('D3').font = { bold: true, size: 12 };

    const totalPkQty = pkRows.reduce((s, r) => s + (Number(r.palletQty) || 0), 0);
    ws.getCell('E4').value = 'Tháng/ ngày';
    ws.getCell('E4').font = { bold: true, size: 10 };
    ws.getCell('O4').value = {
      formula: `SUBTOTAL(9,O6:O${Math.max(6, pkRows.length + 5)})`,
      result: totalPkQty,
    };
    ws.getCell('O4').font = { bold: true, size: 11, color: { argb: 'FF1E293B' } };
    ws.getCell('O4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
    ws.getCell('O4').numFmt = '#,##0';
    ws.getCell('O4').alignment = { horizontal: 'center', vertical: 'middle' };

    const headers = [
      'Người\nkiểm\ntra',
      'Tình trạng',
      'Phân loại JP',
      'NO',
      'Date\nNgày',
      'Model',
      '料號\nMã hàng',
      '銷單號碼\nDN',
      'THỊ TRƯỜNG',
      'NCU/CU',
      'Remark',
      'LAYER',
      'Type',
      'Fowarder',
      '數量\nSố lượng\nPallet',
      '空箱\nHộp trống',
      '實物件數\nHộp có hàng',
      '總件數\nTổng số hộp',
      '實物重量\ncân nặng',
      '棧板號碼\nSố Pallet /\nCarton ID',
      'Tem OVERPACK và tem cháy nổ (V/X)',
      'Packing List\n(V/X)',
      'Tem địa chỉ- tem pallet IMEI (V/X)',
      'SL thực tế & tem giống nhau (V/X)',
      'Cao (cm)',
      'Dài (cm)',
      'Rộng (cm)',
      'In tem',
      'Dán tem',
      'Tem OVERPACK và tem cháy nổ (V/X)',
      'Packing List\n(V/X)',
      'Tem địa chỉ- tem pallet IMEI (V/X)',
      'SL thực tế & tem giống nhau (V/X)',
      'Cao (cm)',
      'Dài (cm)',
      'Rộng (cm)',
    ];

    const hr = ws.getRow(5);
    hr.height = 46;
    headers.forEach((h, i) => {
      const c = hr.getCell(i + 1);
      c.value = h;
      c.font = { bold: true, size: 9, color: { argb: 'FF0F172A' } };
      let bg = 'FFE2E8F0';
      if (i >= 14 && i <= 17) bg = 'FFDBEAFE';
      else if (i >= 20 && i <= 26) bg = 'FFDCFCE7';
      else if (i === 27 || i === 28) bg = 'FFFEF3C7';
      else if (i >= 29) bg = 'FFEDE9FE';
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = HEADER_BORDER;
    });

    const pkGroupColors = buildMultiPalletColorMap(pkRows, { startIndex: 0 });

    pkRows.forEach((row, idx) => {
      const rIdx = idx + 6;
      const r = ws.getRow(rIdx);
      r.height = 20;
      const groupHex = pkGroupColors.get(buildMultiPalletGroupKey(row));
      const groupArgb = groupHex ? `FF${groupHex.slice(1).toUpperCase()}` : null;

      const vals = [
        row.checker || '',
        row.statusOk,
        row.boxPerLayerJp || '-',
        { formula: 'ROW()-5', result: idx + 1 },
        toExcelDate(row.shipDate),
        row.model || '-',
        row.sku || '',
        row.dn || '',
        row.country || '',
        row.ncuCu || '',
        row.remark || '',
        row.layer || '-',
        row.ct || '-',
        row.forwarder || '',
        Number(row.palletQty) || 0,
        {
          formula: `IFERROR(IF(N${rIdx}="DHL Express",0,(ROUNDUP(Q${rIdx}/C${rIdx},0)*C${rIdx})-Q${rIdx}),"-")`,
          result: row.emptyBoxes,
        },
        {
          formula: `IFERROR(ROUNDUP(O${rIdx}/M${rIdx},0),"-")`,
          result: row.filledBoxes,
        },
        { formula: `SUM(P${rIdx}:Q${rIdx})`, result: row.totalBoxes },
        row.weight || '',
        row.palletId || '',
        row.checkOverpack1 || '',
        row.checkPackingList1 || '',
        row.checkAddressImei1 || '',
        row.checkQtyMatch1 || '',
        row.height1 || '',
        row.length1 || '',
        row.width1 || '',
        row.printLabel || '',
        row.pasteLabel || '',
        row.checkOverpack2 || '',
        row.checkPackingList2 || '',
        row.checkAddressImei2 || '',
        row.checkQtyMatch2 || '',
        row.height2 || '',
        row.length2 || '',
        row.width2 || '',
      ];

      vals.forEach((v, ci) => {
        const cell = r.getCell(ci + 1);
        cell.value = v;
        cell.font = { size: 9.5 };
        cell.border = THIN_BORDER;
        if (ci === 4 && row.shipDate) cell.numFmt = 'dd/mm/yyyy';
        if (ci >= 14 && ci <= 17) cell.numFmt = '#,##0';
        if (groupArgb && ci >= 4 && ci <= 17) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: groupArgb } };
        }
        if (ci === 11 && row.layer === 'Non Full Pallet') {
          if (groupArgb) {
            cell.font = { size: 9.5, bold: true, color: { argb: 'FFC00000' } };
          } else {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
            cell.font = { size: 9.5, bold: true, color: { argb: 'FF92400E' } };
          }
        }
        cell.alignment = {
          horizontal: ci === 6 || ci === 10 || ci === 19 ? 'left' : 'center',
          vertical: 'middle',
        };
      });
    });

    ws.autoFilter = `A5:AJ${Math.max(5, pkRows.length + 5)}`;
    ws.pageSetup = {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      paperSize: 9,
    };
  }

  // ---------------- 4. Sheet4 (Tổng hợp ma trận) ----------------
  if (includeSheets.summary) {
    const ws = wb.addWorksheet('Sheet4', { views: [{ state: 'frozen', ySplit: 1, xSplit: 1 }] });
    ws.getColumn(1).width = 18;
    matrix.dates.forEach((_, i) => {
      ws.getColumn(i + 2).width = 12;
    });
    ws.getColumn(matrix.dates.length + 2).width = 13;

    const hr = ws.getRow(1);
    hr.height = 26;
    const h0 = hr.getCell(1);
    h0.value = 'ngày ship';
    h0.font = { bold: true, size: 10 };
    h0.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    h0.alignment = { horizontal: 'center', vertical: 'middle' };
    h0.border = HEADER_BORDER;

    matrix.dates.forEach((d, idx) => {
      const c = hr.getCell(idx + 2);
      c.value = toExcelDate(d);
      c.numFmt = 'dd/mm/yyyy';
      c.font = { bold: true, size: 9.5 };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = HEADER_BORDER;
    });

    const totalColHeader = hr.getCell(matrix.dates.length + 2);
    totalColHeader.value = 'Tổng';
    totalColHeader.font = { bold: true, size: 10 };
    totalColHeader.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
    totalColHeader.alignment = { horizontal: 'center', vertical: 'middle' };
    totalColHeader.border = HEADER_BORDER;

    matrix.rows.forEach((row, rIdx0) => {
      const rIdx = rIdx0 + 2;
      const r = ws.getRow(rIdx);
      const skuCell = r.getCell(1);
      skuCell.value = row.sku;
      skuCell.font = { bold: true, size: 9.5 };
      skuCell.border = THIN_BORDER;

      matrix.dates.forEach((d, cIdx0) => {
        const colLetter = ws.getColumn(cIdx0 + 2).letter;
        const c = r.getCell(cIdx0 + 2);
        const val = row.values[d] || 0;
        if (includeSheets.checkSheet) {
          c.value = {
            formula: `SUMIFS('Check sheet PK'!$O:$O,'Check sheet PK'!$G:$G,$A${rIdx},'Check sheet PK'!$E:$E,${colLetter}$1)`,
            result: val,
          };
        } else {
          c.value = val;
        }
        c.numFmt = '#,##0';
        c.font = { size: 9.5, color: { argb: val > 0 ? 'FF0F172A' : 'FF94A3B8' } };
        c.alignment = { horizontal: 'right', vertical: 'middle' };
        c.border = THIN_BORDER;
      });

      const lastCol = ws.getColumn(matrix.dates.length + 1).letter;
      const tc = r.getCell(matrix.dates.length + 2);
      tc.value =
        matrix.dates.length > 0
          ? { formula: `SUM(B${rIdx}:${lastCol}${rIdx})`, result: row.rowTotal }
          : row.rowTotal;
      tc.numFmt = '#,##0';
      tc.font = { bold: true, size: 9.5 };
      tc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      tc.alignment = { horizontal: 'right', vertical: 'middle' };
      tc.border = THIN_BORDER;
    });

    // Dòng tổng cộng
    const sumRowIdx = matrix.rows.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    const lbl = sumRow.getCell(1);
    lbl.value = 'Tổng cộng';
    lbl.font = { bold: true, size: 10 };
    lbl.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
    lbl.border = HEADER_BORDER;

    matrix.dates.forEach((d, cIdx0) => {
      const colLetter = ws.getColumn(cIdx0 + 2).letter;
      const c = sumRow.getCell(cIdx0 + 2);
      c.value =
        matrix.rows.length > 0
          ? {
              formula: `SUM(${colLetter}2:${colLetter}${sumRowIdx - 1})`,
              result: matrix.colTotals[d] || 0,
            }
          : 0;
      c.numFmt = '#,##0';
      c.font = { bold: true, size: 9.5 };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      c.alignment = { horizontal: 'right', vertical: 'middle' };
      c.border = HEADER_BORDER;
    });

    const grandColIdx = matrix.dates.length + 2;
    const grandLetter = ws.getColumn(grandColIdx).letter;
    const gc = sumRow.getCell(grandColIdx);
    gc.value =
      matrix.rows.length > 0
        ? {
            formula: `SUM(${grandLetter}2:${grandLetter}${sumRowIdx - 1})`,
            result: matrix.grandTotal,
          }
        : 0;
    gc.numFmt = '#,##0';
    gc.font = { bold: true, size: 10, color: { argb: 'FF1E293B' } };
    gc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDE68A' } };
    gc.alignment = { horizontal: 'right', vertical: 'middle' };
    gc.border = HEADER_BORDER;
  }

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const stamp = new Date().toISOString().slice(0, 10);
  const finalName = fileName || `ORDER_PACKING_${stamp}.xlsx`;
  const a = document.createElement('a');
  a.href = url;
  a.download = finalName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return finalName;
}
