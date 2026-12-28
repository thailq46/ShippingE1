import * as XLSX from 'xlsx';
import {
  DEFAULT_DELIVERER_ADDRESS,
  DEFAULT_DELIVERER_NAME,
  DEFAULT_REMARK_TEXT,
  rebuildQuantityCells,
} from '../data/defaultTemplates';

const HEADER_DICTIONARY = [
  {key: 'no', patterns: [/^no\.?$/i, /^stt$/i, /^so\s*thu\s*tu/i]},
  {key: 'dnn', patterns: [/^dn+$/i, /\bdnn\b/i, /\bdelivery\s*note\b/i]},
  {key: 'plts', patterns: [/^plts?$/i, /\bpallet/i]},
  {key: 'box', patterns: [/^box(es)?$/i, /\bcarton\b/i, /\bthung\b/i]},
  {key: 'loose', patterns: [/\bloose\b/i, /\bctns?\b/i, /\bproject\b/i]},
  {key: 'gps', patterns: [/^gps$/i, /\bgps\s*qty\b/i]},
  {key: 'inv', patterns: [/^inv(oice)?\.?$/i, /\binvoice\b/i]},
  {key: 'ticket', patterns: [/\bticket\b/i, /\bmovement\b/i]},
  {key: 'pn', patterns: [/^p\/?n$/i, /\bgpn\b/i, /\bpart\s*no/i]},
  {key: 'item', patterns: [/\bma\s*hang\b/i, /\bitem\b/i, /\bmodel\b/i]},
  {key: 'qty', patterns: [/^qty/i, /\bquantity\b/i, /\bpcs\b/i]},
  {key: 'cdsNo', patterns: [/\bcds\b/i, /\bbooking\b/i]},
  {key: 'trackingNo', patterns: [/\btracking\b/i, /\bawb\b/i]},
  {key: 'truckNo', patterns: [/\btruck\s*no\b/i, /\bso\s*xe\b/i, /\bbien\s*so\b/i]},
];

function stripAccents(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
}

function cleanText(value) {
  return String(value ?? '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .trim();
}

function mapHeaderToKey(headerLabel) {
  const normalized = stripAccents(headerLabel).replace(/\s+/g, ' ').trim();
  if (!normalized) return null;
  for (const entry of HEADER_DICTIONARY) {
    if (entry.patterns.some((rx) => rx.test(normalized))) {
      return entry.key;
    }
  }
  return 'custom';
}

function expandMergedGrid(worksheet) {
  const ref = worksheet['!ref'];
  if (!ref) return {grid: [], range: {s: {r: 0, c: 0}, e: {r: 0, c: 0}}};
  const range = XLSX.utils.decode_range(ref);
  const rowCount = Math.min(range.e.r - range.s.r + 1, 120);
  const colCount = Math.min(range.e.c - range.s.c + 1, 30);

  const grid = Array.from({length: rowCount}, () =>
    Array.from({length: colCount}, () => ''),
  );

  for (let r = 0; r < rowCount; r += 1) {
    for (let c = 0; c < colCount; c += 1) {
      const addr = XLSX.utils.encode_cell({r: range.s.r + r, c: range.s.c + c});
      const cell = worksheet[addr];
      if (cell) {
        const val = cell.w != null ? cell.w : cell.v;
        grid[r][c] = cleanText(val);
      }
    }
  }

  // Record merged cell anchors so headers/labels propagate safely
  const mergeMap = new Map();
  (worksheet['!merges'] || []).forEach((merge) => {
    const startR = merge.s.r - range.s.r;
    const startC = merge.s.c - range.s.c;
    const endR = merge.e.r - range.s.r;
    const endC = merge.e.c - range.s.c;
    if (startR < 0 || startC < 0 || startR >= rowCount || startC >= colCount) {
      return;
    }
    const anchorValue = grid[startR][startC];
    for (let r = startR; r <= Math.min(endR, rowCount - 1); r += 1) {
      for (let c = startC; c <= Math.min(endC, colCount - 1); c += 1) {
        if (r === startR && c === startC) {
          mergeMap.set(`${r}:${c}`, endC - startC + 1);
        } else {
          grid[r][c] = '';
          mergeMap.set(`${r}:${c}`, 0); // covered cell
        }
        if (r === startR && c > startC) {
          // Track covered header spans separately
        }
      }
    }
    void anchorValue;
  });

  return {grid, mergeMap, range, rowCount, colCount};
}

function getColumnWidthUnits(worksheet, colIndex) {
  const cols = worksheet['!cols'];
  if (!cols || !cols[colIndex]) return 12;
  const info = cols[colIndex];
  if (Number.isFinite(info.wch) && info.wch > 0) return info.wch;
  if (Number.isFinite(info.wpx) && info.wpx > 0) return info.wpx / 7.5;
  if (Number.isFinite(info.width) && info.width > 0) return info.width;
  return 12;
}

function normalizeWidthsTo100(rawWidths) {
  const n = rawWidths.length;
  if (n === 0) return [];
  const total = rawWidths.reduce((sum, w) => sum + (w > 0 ? w : 10), 0);
  const rounded = rawWidths.map((w) =>
    Math.max(4, Math.round(((w > 0 ? w : 10) / total) * 100)),
  );
  const diff = 100 - rounded.reduce((s, v) => s + v, 0);
  if (diff !== 0) {
    let maxIdx = 0;
    for (let i = 1; i < rounded.length; i += 1) {
      if (rounded[i] > rounded[maxIdx]) maxIdx = i;
    }
    rounded[maxIdx] = Math.max(4, rounded[maxIdx] + diff);
  }
  return rounded;
}

function scoreHeaderRow(row) {
  let score = 0;
  let nonEmpty = 0;
  row.forEach((cell) => {
    const val = cleanText(cell);
    if (!val) return;
    nonEmpty += 1;
    const key = mapHeaderToKey(val);
    if (key && key !== 'custom') score += 3;
    else if (val.length <= 28) score += 0.5;
  });
  if (nonEmpty < 4) return 0;
  return score;
}

function extractSurroundingValue(grid, labelPattern) {
  for (let r = 0; r < grid.length; r += 1) {
    const row = grid[r];
    for (let c = 0; c < row.length; c += 1) {
      const cell = row[c];
      if (!cell) continue;
      if (labelPattern.test(stripAccents(cell))) {
        // Look right in same row for first non-empty value
        for (let k = c + 1; k < row.length; k += 1) {
          if (row[k]) return row[k];
        }
        // Or value after colon in same cell
        const colonIdx = cell.indexOf(':');
        if (colonIdx >= 0) {
          const after = cell.slice(colonIdx + 1).trim();
          if (after) return after;
        }
      }
    }
  }
  return '';
}

export function parseTemplateWorkbook(arrayBuffer, fileName = 'template.xlsx') {
  const warnings = [];
  const workbook = XLSX.read(arrayBuffer, {type: 'array', cellStyles: true});
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) {
    throw new Error('File Excel mẫu không có sheet nào.');
  }
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) {
    throw new Error(`Không đọc được sheet "${sheetName}".`);
  }

  const {grid, mergeMap, range} = expandMergedGrid(worksheet);
  if (grid.length === 0) {
    throw new Error('Sheet đầu tiên của file Excel mẫu đang trống.');
  }

  // Scan rows 1..30 to find the table header row
  const scanLimit = Math.min(30, grid.length);
  let bestRowIdx = -1;
  let bestScore = 0;
  for (let r = 0; r < scanLimit; r += 1) {
    const score = scoreHeaderRow(grid[r]);
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  if (bestRowIdx < 0 || bestScore < 6) {
    throw new Error(
      'Không tự nhận diện được dòng tiêu đề bảng hàng hóa trong 30 dòng đầu. Bạn có thể tạo/sửa cột thủ công.',
    );
  }

  // Extract columns from bestRowIdx (respecting horizontal merge spans)
  const headerRow = grid[bestRowIdx];
  const columns = [];
  const rawWidths = [];

  for (let c = 0; c < headerRow.length; c += 1) {
    const spanFlag = mergeMap.get(`${bestRowIdx}:${c}`);
    if (spanFlag === 0) continue; // covered by previous merge
    const label = cleanText(headerRow[c]);
    if (!label) continue;
    const span = spanFlag && spanFlag > 1 ? spanFlag : 1;
    let widthUnits = 0;
    for (let s = 0; s < span; s += 1) {
      widthUnits += getColumnWidthUnits(worksheet, range.s.c + c + s);
    }

    const mappedKey = mapHeaderToKey(label);
    const key = mappedKey || 'custom';
    if (key === 'custom') {
      warnings.push(
        `Cột "${label.replace(/\n/g, ' ')}" chưa khớp từ điển — tạm gán trường "custom", vui lòng kiểm tra lại.`,
      );
    }
    columns.push({key, label});
    rawWidths.push(widthUnits);
  }

  if (columns.length === 0) {
    throw new Error('Không trích xuất được cột nào từ dòng tiêu đề.');
  }

  const normalizedWidths = normalizeWidthsTo100(rawWidths);
  const schemaColumns = columns.map((col, idx) => ({
    key: col.key,
    label: col.label,
    width: normalizedWidths[idx],
  }));

  // Extract surrounding metadata
  const allText = grid
    .map((row) => row.filter(Boolean).join(' '))
    .filter(Boolean)
    .join('\n');
  const allTextAscii = stripAccents(allText);

  // Carrier name guess: first short non-generic line above header row
  let detectedForwarder = '';
  for (let r = 0; r < Math.min(bestRowIdx, 6); r += 1) {
    const firstNonEmpty = grid[r].find(
      (cell) =>
        cell &&
        !/bien ban|cargo delivery|xac nhan|ngay|gio|date|time/i.test(
          stripAccents(cell),
        ),
    );
    if (firstNonEmpty) {
      detectedForwarder = firstNonEmpty.split('\n')[0].trim();
      break;
    }
  }
  if (!detectedForwarder) {
    detectedForwarder = fileName.replace(/\.(xlsx|xlsm|xls)$/i, '').trim();
  }

  const delivererName =
    extractSurroundingValue(grid, /cong ty giao hang|deliver\s*\)/i) ||
    DEFAULT_DELIVERER_NAME;
  const delivererAddress =
    extractSurroundingValue(grid, /dia chi\s*\(\s*address/i) ||
    DEFAULT_DELIVERER_ADDRESS;

  const remarkLine =
    grid
      .flat()
      .find((cell) => /ghi chu|remark/i.test(stripAccents(cell))) ||
    DEFAULT_REMARK_TEXT;

  const damageLine =
    grid
      .flat()
      .find((cell) =>
        /mop meo|sut me|no dent|no chipped|nguyen ven/i.test(
          stripAccents(cell),
        ),
      ) || '';

  const showWeightColumn = /\bKG\b/i.test(allTextAscii);
  const unitLabel = /\bCTNS?\b/i.test(allTextAscii) && !/\bPALLET/i.test(allTextAscii)
    ? 'CTNs'
    : 'Pallet';

  const hasLogisticsRole = /\blogistics\b/i.test(allTextAscii);
  const warehouseLabel = hasLogisticsRole ? 'Logistics' : 'Warehouse';

  const showAttachmentConfirmation =
    /yes\s*\(\s*co\s*\)|kem theo chung tu|attached with cargo/i.test(
      allTextAscii,
    );

  const draftSchema = {
    displayForwarder: detectedForwarder,
    templateFile: fileName,
    signatureCarrier: detectedForwarder,
    delivererName,
    delivererAddress,
    headerAlignment: 'center',
    columns: schemaColumns,
    quantityCells: rebuildQuantityCells(schemaColumns, showWeightColumn),
    showWeightColumn,
    unitLabel,
    metricKey: 'plts',
    metricLabel: unitLabel,
    remarkPosition: 'after-grid',
    remarkText: remarkLine,
    damageNote: damageLine,
    warehouseLabel,
    signatureRoles: [
      warehouseLabel,
      'Security',
      'Driver (Lái xe)',
      'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)',
    ],
    showAttachmentConfirmation,
    attachmentLabelSpan: Math.min(4, Math.max(2, schemaColumns.length - 2)),
    attachmentOptionSpan: Math.max(
      1,
      Math.floor(Math.min(4, schemaColumns.length - 2) / 2),
    ),
  };

  return {
    sheetName,
    headerRowNumber: bestRowIdx + range.s.r + 1,
    draftSchema,
    warnings,
  };
}
