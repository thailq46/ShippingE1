import ExcelJS from 'exceljs';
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
  {
    key: 'truckNo',
    patterns: [/\btruck\s*no\b/i, /\bso\s*xe\b/i, /\bbien\s*so\b/i],
  },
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

function extractExcelJsCellText(cellValue) {
  if (cellValue == null) return '';
  if (typeof cellValue === 'string' || typeof cellValue === 'number') {
    return cleanText(cellValue);
  }
  if (cellValue instanceof Date) {
    return cleanText(cellValue.toLocaleDateString('vi-VN'));
  }
  if (typeof cellValue === 'object') {
    if (Array.isArray(cellValue.richText)) {
      return cleanText(cellValue.richText.map((rt) => rt.text || '').join(''));
    }
    if (cellValue.text != null) return cleanText(cellValue.text);
    if (cellValue.result != null) return cleanText(cellValue.result);
  }
  return cleanText(cellValue);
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
        for (let k = c + 1; k < row.length; k += 1) {
          if (row[k]) return row[k];
        }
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

function buildSchemaFromGrid({
  grid,
  mergeMap,
  colWidths,
  sheetName,
  rowOffset = 1,
  fileName,
  headerAlignment = 'center',
}) {
  const warnings = [];
  if (grid.length === 0) {
    throw new Error('Sheet đầu tiên của file Excel mẫu đang trống.');
  }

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

  const headerRow = grid[bestRowIdx];
  const columns = [];
  const rawWidths = [];

  for (let c = 0; c < headerRow.length; c += 1) {
    const spanFlag = mergeMap.get(`${bestRowIdx}:${c}`);
    if (spanFlag === 0) continue;
    const label = cleanText(headerRow[c]);
    if (!label) continue;
    const span = spanFlag && spanFlag > 1 ? spanFlag : 1;
    let widthUnits = 0;
    for (let s = 0; s < span; s += 1) {
      const w = colWidths[c + s];
      widthUnits += Number.isFinite(w) && w > 0 ? w : 12;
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

  const allText = grid
    .map((row) => row.filter(Boolean).join(' '))
    .filter(Boolean)
    .join('\n');
  const allTextAscii = stripAccents(allText);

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
    grid.flat().find((cell) => /ghi chu|remark/i.test(stripAccents(cell))) ||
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
  const unitLabel =
    /\bCTNS?\b/i.test(allTextAscii) && !/\bPALLET/i.test(allTextAscii)
      ? 'CTNs'
      : 'Pallet';
  const warehouseLabel = /\blogistics\b/i.test(allTextAscii)
    ? 'Logistics'
    : 'Warehouse';
  const showAttachmentConfirmation =
    /yes\s*\(\s*co\s*\)|kem theo chung tu|attached with cargo/i.test(
      allTextAscii,
    );

  return {
    sheetName,
    headerRowNumber: bestRowIdx + rowOffset,
    warnings,
    draftSchema: {
      displayForwarder: detectedForwarder,
      templateFile: fileName,
      signatureCarrier: detectedForwarder,
      delivererName,
      delivererAddress,
      headerAlignment,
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
    },
  };
}

// Primary parser using ExcelJS for .xlsx / .xlsm (exact widths, merges, richText, alignment)
async function parseWithExcelJs(arrayBuffer, fileName) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);
  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    throw new Error('File Excel mẫu không có sheet nào.');
  }

  const rowCount = Math.min(worksheet.rowCount || 0, 120);
  const colCount = Math.min(worksheet.columnCount || 0, 30);
  const grid = Array.from({length: rowCount}, () =>
    Array.from({length: colCount}, () => ''),
  );
  const colWidths = Array.from({length: colCount}, (_, c) => {
    const col = worksheet.getColumn(c + 1);
    return Number.isFinite(col?.width) && col.width > 0 ? col.width : 12;
  });

  for (let r = 1; r <= rowCount; r += 1) {
    const row = worksheet.getRow(r);
    for (let c = 1; c <= colCount; c += 1) {
      grid[r - 1][c - 1] = extractExcelJsCellText(row.getCell(c).value);
    }
  }

  // Handle merged cells accurately
  const mergeMap = new Map();
  const merges = worksheet.model?.merges || [];
  merges.forEach((rangeStr) => {
    const [startRef, endRef] = String(rangeStr).split(':');
    if (!startRef || !endRef) return;
    const start = XLSX.utils.decode_cell(startRef);
    const end = XLSX.utils.decode_cell(endRef);
    if (start.r >= rowCount || start.c >= colCount) return;
    for (let r = start.r; r <= Math.min(end.r, rowCount - 1); r += 1) {
      for (let c = start.c; c <= Math.min(end.c, colCount - 1); c += 1) {
        if (r === start.r && c === start.c) {
          mergeMap.set(`${r}:${c}`, end.c - start.c + 1);
        } else {
          grid[r][c] = '';
          mergeMap.set(`${r}:${c}`, 0);
        }
      }
    }
  });

  // Detect title alignment from top row if styled
  let headerAlignment = 'center';
  const topAlign = worksheet.getRow(1).getCell(1)?.alignment?.horizontal;
  if (topAlign === 'left' || topAlign === 'center') {
    headerAlignment = topAlign;
  }

  return buildSchemaFromGrid({
    grid,
    mergeMap,
    colWidths,
    sheetName: worksheet.name,
    rowOffset: 1,
    fileName,
    headerAlignment,
  });
}

// Legacy BIFF8 .xls fallback using SheetJS (xlsx)
function parseLegacyXls(arrayBuffer, fileName) {
  const workbook = XLSX.read(arrayBuffer, {type: 'array', cellStyles: true});
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) {
    throw new Error('File Excel mẫu không có sheet nào.');
  }
  const worksheet = workbook.Sheets[sheetName];
  const ref = worksheet['!ref'];
  if (!ref) {
    throw new Error('Sheet đầu tiên của file Excel mẫu đang trống.');
  }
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
      if (cell) grid[r][c] = cleanText(cell.w != null ? cell.w : cell.v);
    }
  }

  const mergeMap = new Map();
  (worksheet['!merges'] || []).forEach((merge) => {
    const startR = merge.s.r - range.s.r;
    const startC = merge.s.c - range.s.c;
    const endR = merge.e.r - range.s.r;
    const endC = merge.e.c - range.s.c;
    if (startR < 0 || startC < 0 || startR >= rowCount || startC >= colCount) {
      return;
    }
    for (let r = startR; r <= Math.min(endR, rowCount - 1); r += 1) {
      for (let c = startC; c <= Math.min(endC, colCount - 1); c += 1) {
        if (r === startR && c === startC) {
          mergeMap.set(`${r}:${c}`, endC - startC + 1);
        } else {
          grid[r][c] = '';
          mergeMap.set(`${r}:${c}`, 0);
        }
      }
    }
  });

  const colWidths = Array.from({length: colCount}, (_, c) => {
    const info = worksheet['!cols']?.[range.s.c + c];
    if (Number.isFinite(info?.wch) && info.wch > 0) return info.wch;
    if (Number.isFinite(info?.wpx) && info.wpx > 0) return info.wpx / 7.5;
    if (Number.isFinite(info?.width) && info.width > 0) return info.width;
    return 12;
  });

  return buildSchemaFromGrid({
    grid,
    mergeMap,
    colWidths,
    sheetName,
    rowOffset: range.s.r + 1,
    fileName,
  });
}

export async function parseTemplateWorkbook(
  arrayBuffer,
  fileName = 'template.xlsx',
) {
  if (/\.xls$/i.test(fileName)) {
    return parseLegacyXls(arrayBuffer, fileName);
  }
  return parseWithExcelJs(arrayBuffer, fileName);
}
