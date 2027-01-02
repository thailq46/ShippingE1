import * as XLSX from 'xlsx';
import {DEFAULT_SHIPMENT_COLUMN_CONFIG} from '../constants/storageKeys.js';

const FAST_READ_OPTIONS = {
  type: 'array',
  cellDates: false,
  cellFormula: false,
  cellHTML: false,
  cellStyles: false,
  cellText: false,
  cellNF: false,
  bookVBA: false,
};

const HEADER_SCAN_ROWS = 50;
const CELL_ADDR_RE = /^([A-Z]+)(\d+)$/;

export function getDefaultColumnConfig() {
  return {...DEFAULT_SHIPMENT_COLUMN_CONFIG};
}

export function normalizeHeader(value) {
  return String(value ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

export function normalizeKey(value) {
  return String(value ?? '')
    .normalize('NFKC')
    .trim()
    .toUpperCase();
}

function parseQuantity(value) {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }
  const raw = String(value ?? '').replace(/[,\s]/g, '');
  if (!raw) return null;
  const number = Number(raw);
  return Number.isFinite(number) ? number : null;
}

function formatDate(dayValue, monthValue, yearValue) {
  const day = Number(dayValue);
  const month = Number(monthValue);
  const year = Number(yearValue);
  const date = new Date(year, month - 1, day);
  if (
    !Number.isInteger(year) ||
    year < 1900 ||
    !Number.isInteger(month) ||
    month < 1 ||
    month > 12 ||
    !Number.isInteger(day) ||
    day < 1 ||
    date.getFullYear() !== year ||
    date.getMonth() !== month - 1 ||
    date.getDate() !== day
  ) {
    throw new Error('ngày không hợp lệ.');
  }
  return `${String(day).padStart(2, '0')}/${String(month).padStart(2, '0')}/${year}`;
}

/**
 * Pure UTC conversion for Excel 1900 epoch serial numbers (matches Excel & SheetJS
 * without depending on XLSX.SSF which differs across Node ESM vs browser bundles).
 */
function parseExcelSerialDate(serial) {
  const num = Number(serial);
  if (!Number.isFinite(num) || num < 1 || num >= 2958466) return null;
  const wholeDays = Math.floor(num);
  // Excel Lotus 1-2-3 leap-year bug treats serial 60 as 1900-02-29
  if (wholeDays === 60) return null;
  const ms =
    wholeDays >= 61
      ? (wholeDays - 25569) * 86400000
      : Date.UTC(1900, 0, 1) + (wholeDays - 1) * 86400000;
  const dt = new Date(ms);
  if (Number.isNaN(dt.getTime()) || dt.getUTCFullYear() < 1900) return null;
  return formatDate(dt.getUTCDate(), dt.getUTCMonth() + 1, dt.getUTCFullYear());
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return formatDate(
      value.getDate(),
      value.getMonth() + 1,
      value.getFullYear(),
    );
  }

  const raw = String(value ?? '').trim();
  if (!raw) return '';

  if (typeof value === 'number' || /^\d{1,5}(?:\.\d+)?$/.test(raw)) {
    const fromSerial = parseExcelSerialDate(value);
    if (fromSerial) return fromSerial;
  }

  const isoDate = raw.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (isoDate) return formatDate(isoDate[3], isoDate[2], isoDate[1]);

  const numericDate = raw.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (numericDate) {
    let day = Number(numericDate[1]);
    let month = Number(numericDate[2]);
    if (day <= 12 && month > 12) [day, month] = [month, day];
    return formatDate(day, month, numericDate[3]);
  }

  const namedDate = raw.match(/^(\d{1,2})[-/\s.]([a-z]{3,})[-/\s.](\d{4})$/i);
  if (namedDate) {
    const month = new Date(`${namedDate[2]} 1, 2000`).getMonth() + 1;
    if (month >= 1 && month <= 12) {
      return formatDate(namedDate[1], month, namedDate[3]);
    }
  }

  throw new Error(`Không nhận dạng được ngày Shipment "${raw}".`);
}

export function validateColumnConfig(config) {
  const validated = {};
  Object.keys(DEFAULT_SHIPMENT_COLUMN_CONFIG).forEach((key) => {
    const aliases = String(config?.[key] ?? '')
      .split(',')
      .map((alias) => alias.trim())
      .filter(Boolean);
    if (aliases.length === 0) {
      throw new Error(`Cần cấu hình ít nhất một tên cột cho "${key}".`);
    }
    validated[key] = aliases.join(', ');
  });
  return validated;
}

function normalizeColumnConfig(config) {
  return Object.fromEntries(
    Object.entries(validateColumnConfig(config)).map(([key, aliases]) => [
      key,
      aliases.split(',').map(normalizeHeader).filter(Boolean),
    ]),
  );
}

/**
 * Single-pass sparse worksheet scanner:
 * - Ignores ghost formatted columns (e.g. CGY4 A1:XEW1394) and blank trailing rows.
 * - Captures raw header candidates for the first 50 rows without allocating a dense 2D array.
 */
function inspectWorksheet(worksheet) {
  let maxRow = -1;
  const headerRows = new Map(); // rowIdx (0..49) -> Map<colIdx, rawVal>
  const keys = Object.keys(worksheet);

  for (let i = 0; i < keys.length; i += 1) {
    const key = keys[i];
    if (key.charCodeAt(0) === 33) continue; // skip '!ref', '!merges', etc.
    const cell = worksheet[key];
    if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null || cell.v === '') {
      continue;
    }
    const match = CELL_ADDR_RE.exec(key);
    if (!match) continue;
    const rowIdx = Number(match[2]) - 1;
    if (rowIdx > maxRow) maxRow = rowIdx;
    if (rowIdx < HEADER_SCAN_ROWS) {
      let rowMap = headerRows.get(rowIdx);
      if (!rowMap) {
        rowMap = new Map();
        headerRows.set(rowIdx, rowMap);
      }
      const colIdx = XLSX.utils.decode_col(match[1]);
      rowMap.set(colIdx, cell.v);
    }
  }

  return {maxRow, headerRows};
}

function resolveHeaderMatch(headerRows, columnConfig) {
  const rowIndices = [...headerRows.keys()].sort((a, b) => a - b);
  const configKeys = Object.keys(columnConfig);

  for (const rowIdx of rowIndices) {
    const rowMap = headerRows.get(rowIdx);
    // Keep lowest column index per normalized header (matches Array.indexOf semantics)
    const firstColByNorm = new Map();
    const sortedCols = [...rowMap.keys()].sort((a, b) => a - b);
    for (const colIdx of sortedCols) {
      const norm = normalizeHeader(rowMap.get(colIdx));
      if (norm && !firstColByNorm.has(norm)) {
        firstColByNorm.set(norm, colIdx);
      }
    }

    const matchedCols = {};
    let allFound = true;
    for (const key of configKeys) {
      const aliases = columnConfig[key];
      let foundCol = -1;
      for (const alias of aliases) {
        if (firstColByNorm.has(alias)) {
          foundCol = firstColByNorm.get(alias);
          break;
        }
      }
      if (foundCol < 0) {
        allFound = false;
        break;
      }
      matchedCols[key] = foundCol;
    }

    if (allFound) {
      return {
        headerRowIndex: rowIdx,
        dnColumn: matchedCols.dn,
        gpnColumn: matchedCols.gpn,
        dateColumn: matchedCols.date,
        quantityColumn: matchedCols.quantity,
        dateColumnName: String(rowMap.get(matchedCols.date) ?? '').trim(),
      };
    }
  }

  throw new Error(
    'Không tìm thấy đủ các cột theo cấu hình trong 50 dòng đầu. Kiểm tra lại tên cột trong Cấu hình cột Shipment.',
  );
}

function readCellValue(worksheet, addr) {
  const cell = worksheet[addr];
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) {
    return '';
  }
  return cell.v;
}

export async function parseShipmentWorkbook(
  arrayBuffer,
  configuredColumnNames = DEFAULT_SHIPMENT_COLUMN_CONFIG,
) {
  const byteLength =
    arrayBuffer?.byteLength ?? arrayBuffer?.length ?? 0;
  if (!arrayBuffer || byteLength === 0) {
    throw new Error('File Shipment trống hoặc không hợp lệ.');
  }

  const columnConfig = normalizeColumnConfig(configuredColumnNames);

  const metadata = XLSX.read(arrayBuffer, {
    type: 'array',
    bookSheets: true,
  });
  if (!metadata.SheetNames || metadata.SheetNames.length === 0) {
    throw new Error('File Shipment không có sheet nào.');
  }

  const sheetName =
    metadata.SheetNames.find(
      (name) => normalizeHeader(name) === 'shippingplan',
    ) ||
    metadata.SheetNames.find((name) =>
      normalizeHeader(name).includes('shipping'),
    ) ||
    metadata.SheetNames[0];

  // Fast path: skip formulas, styles, HTML, formatted text, number formats & VBA
  const workbook = XLSX.read(arrayBuffer, {
    ...FAST_READ_OPTIONS,
    sheets: [sheetName],
  });
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) {
    throw new Error(`Không đọc được sheet "${sheetName}".`);
  }

  const {maxRow, headerRows} = inspectWorksheet(worksheet);
  const {
    headerRowIndex,
    dnColumn,
    gpnColumn,
    dateColumn,
    quantityColumn,
    dateColumnName,
  } = resolveHeaderMatch(headerRows, columnConfig);

  const dnColLetter = XLSX.utils.encode_col(dnColumn);
  const gpnColLetter = XLSX.utils.encode_col(gpnColumn);
  const dateColLetter = XLSX.utils.encode_col(dateColumn);
  const qtyColLetter = XLSX.utils.encode_col(quantityColumn);

  const pairs = new Map();
  const dateCache = new Map();
  let formulaWorksheet = null; // lazily loaded ONLY if a valid row has a blank quantity
  let matchedRows = 0;
  let skippedRows = 0;
  let missingDnRows = 0;
  let missingDateRows = 0;

  for (let rowIndex = headerRowIndex + 1; rowIndex <= maxRow; rowIndex += 1) {
    const excelRow = rowIndex + 1;
    const rawDn = readCellValue(worksheet, `${dnColLetter}${excelRow}`);
    const rawGpn = readCellValue(worksheet, `${gpnColLetter}${excelRow}`);
    const rawShipmentDate = readCellValue(worksheet, `${dateColLetter}${excelRow}`);
    const rawQuantity = readCellValue(worksheet, `${qtyColLetter}${excelRow}`);

    const dn = String(rawDn).trim();
    const gpn = String(rawGpn).trim();
    if (
      !dn &&
      !gpn &&
      String(rawShipmentDate).trim() === '' &&
      String(rawQuantity).trim() === ''
    ) {
      continue;
    }
    if (!dn || !gpn) {
      skippedRows += 1;
      if (gpn && !dn) missingDnRows += 1;
      continue;
    }
    if (rawShipmentDate === '' || String(rawShipmentDate).trim() === '') {
      skippedRows += 1;
      missingDateRows += 1;
      continue;
    }

    const cacheKey =
      rawShipmentDate instanceof Date
        ? `d:${rawShipmentDate.getTime()}`
        : `${typeof rawShipmentDate}:${rawShipmentDate}`;
    let shipmentDate = dateCache.get(cacheKey);
    if (shipmentDate === undefined) {
      try {
        shipmentDate = parseDate(rawShipmentDate);
      } catch (error) {
        throw new Error(`Dòng ${excelRow}: ${error.message}`);
      }
      dateCache.set(cacheKey, shipmentDate);
    }

    const quantity = parseQuantity(rawQuantity);
    if (quantity == null) {
      // Lazy single-time formula check preserves uncached-formula warning without slowing normal files
      if (!formulaWorksheet) {
        // `sheetStubs: true` is required so SheetJS exposes formula cells lacking cached values
        const wbWithFormula = XLSX.read(arrayBuffer, {
          ...FAST_READ_OPTIONS,
          cellFormula: true,
          sheetStubs: true,
          sheets: [sheetName],
        });
        formulaWorksheet = wbWithFormula.Sheets[sheetName] || {};
      }
      const formulaCell = formulaWorksheet[`${qtyColLetter}${excelRow}`];
      if (formulaCell && formulaCell.f) {
        throw new Error(
          `Dòng ${excelRow}: công thức SHIPPING QTY chưa có giá trị tính sẵn; hãy mở và lưu lại file trong Excel rồi thử lại.`,
        );
      }
    }

    const dnKey = normalizeKey(dn);
    const gpnKey = normalizeKey(gpn);
    const shipmentDateKey = normalizeKey(shipmentDate);
    const pairKey = `${dnKey}\u001f${shipmentDateKey}\u001f${gpnKey}`;
    const pair = pairs.get(pairKey);
    if (pair) {
      pair.qty += quantity ?? 0;
    } else {
      pairs.set(pairKey, {
        dn,
        dnKey,
        shipmentDate,
        shipmentDateKey,
        gpn,
        gpnKey,
        qty: quantity ?? 0,
      });
    }
    matchedRows += 1;
  }

  if (pairs.size === 0) {
    throw new Error('Không tìm thấy dòng dữ liệu có đủ cả DN và GPN.');
  }

  return {
    sheetName,
    dateColumnName,
    matchedRows,
    uniquePairs: pairs.size,
    skippedRows,
    missingDnRows,
    missingDateRows,
    items: Array.from(pairs.values()),
  };
}

let sharedWorker = null;
let workerDisabled = false;
let workerRequestSeq = 0;
const pendingWorkerRequests = new Map();

function getShipmentWorker() {
  if (workerDisabled || typeof Worker === 'undefined') return null;
  if (sharedWorker) return sharedWorker;
  try {
    const worker = new Worker(
      new URL('../workers/shipmentParser.worker.js', import.meta.url),
      {type: 'module'},
    );
    worker.onmessage = (event) => {
      const {id, ok, result, error} = event.data || {};
      const pending = pendingWorkerRequests.get(id);
      if (!pending) return;
      pendingWorkerRequests.delete(id);
      if (ok) pending.resolve(result);
      else pending.reject(new Error(error || 'Không đọc được file Shipment.'));
    };
    worker.onerror = () => {
      workerDisabled = true;
      pendingWorkerRequests.forEach((pending) => {
        const err = new Error('Lỗi luồng nền khi đọc file Shipment.');
        err.code = 'WORKER_UNAVAILABLE';
        pending.reject(err);
      });
      pendingWorkerRequests.clear();
      worker.terminate();
      if (sharedWorker === worker) sharedWorker = null;
    };
    sharedWorker = worker;
    return worker;
  } catch {
    workerDisabled = true;
    return null;
  }
}

export async function parseShipmentWorkbookAsync(
  arrayBuffer,
  configuredColumnNames = DEFAULT_SHIPMENT_COLUMN_CONFIG,
) {
  const worker = getShipmentWorker();
  if (!worker) {
    // Fallback if Web Workers are unavailable or blocked (e.g., Apps Script HtmlService sandbox)
    await new Promise((resolve) => setTimeout(resolve, 0));
    return parseShipmentWorkbook(arrayBuffer, configuredColumnNames);
  }
  try {
    return await new Promise((resolve, reject) => {
      workerRequestSeq += 1;
      const id = workerRequestSeq;
      const transferableBuffer = arrayBuffer.slice(0);
      pendingWorkerRequests.set(id, {resolve, reject});
      worker.postMessage(
        {
          id,
          arrayBuffer: transferableBuffer,
          columnConfig: configuredColumnNames,
        },
        [transferableBuffer],
      );
    });
  } catch (err) {
    if (err?.code === 'WORKER_UNAVAILABLE') {
      await new Promise((resolve) => setTimeout(resolve, 0));
      return parseShipmentWorkbook(arrayBuffer, configuredColumnNames);
    }
    throw err;
  }
}
