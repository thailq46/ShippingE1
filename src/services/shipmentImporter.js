import * as XLSX from 'xlsx';
import {DEFAULT_SHIPMENT_COLUMN_CONFIG} from '../constants/storageKeys';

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
    const parts = XLSX.SSF.parse_date_code(Number(value));
    if (parts && parts.y >= 1900 && parts.m && parts.d) {
      return formatDate(parts.d, parts.m, parts.y);
    }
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
      aliases.split(',').map(normalizeHeader),
    ]),
  );
}

function findColumnIndex(headers, aliases) {
  for (const alias of aliases) {
    const index = headers.indexOf(alias);
    if (index >= 0) return index;
  }
  return -1;
}

function findHeaderRow(rows, columnConfig) {
  const limit = Math.min(rows.length, 50);
  for (let index = 0; index < limit; index += 1) {
    const headers = rows[index].map(normalizeHeader);
    const hasConfiguredColumns = Object.values(columnConfig).every((aliases) =>
      aliases.some((alias) => headers.includes(alias)),
    );
    if (hasConfiguredColumns) return index;
  }
  throw new Error(
    'Không tìm thấy đủ các cột theo cấu hình trong 50 dòng đầu. Kiểm tra lại tên cột trong Cấu hình cột Shipment.',
  );
}

export async function parseShipmentWorkbook(
  arrayBuffer,
  configuredColumnNames = DEFAULT_SHIPMENT_COLUMN_CONFIG,
) {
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

  const workbook = XLSX.read(arrayBuffer, {
    type: 'array',
    sheets: [sheetName],
  });
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) {
    throw new Error(`Không đọc được sheet "${sheetName}".`);
  }

  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: true,
    defval: '',
    blankrows: true,
  });
  const headerRowIndex = findHeaderRow(rows, columnConfig);
  const headers = rows[headerRowIndex].map(normalizeHeader);
  const dnColumn = findColumnIndex(headers, columnConfig.dn);
  const gpnColumn = findColumnIndex(headers, columnConfig.gpn);
  const dateColumn = findColumnIndex(headers, columnConfig.date);
  const dateColumnName = String(rows[headerRowIndex][dateColumn]).trim();
  const quantityColumn = findColumnIndex(headers, columnConfig.quantity);
  const pairs = new Map();
  let matchedRows = 0;
  let skippedRows = 0;
  let missingDnRows = 0;
  let missingDateRows = 0;

  for (
    let rowIndex = headerRowIndex + 1;
    rowIndex < rows.length;
    rowIndex += 1
  ) {
    const row = rows[rowIndex];
    const dn = String(row[dnColumn] ?? '').trim();
    const gpn = String(row[gpnColumn] ?? '').trim();
    const rawShipmentDate = row[dateColumn];
    const rawQuantity = row[quantityColumn];
    if (
      !dn &&
      !gpn &&
      (rawShipmentDate === '' || rawShipmentDate == null) &&
      (rawQuantity === '' || rawQuantity == null)
    ) {
      continue;
    }
    if (!dn || !gpn) {
      skippedRows += 1;
      if (gpn && !dn) missingDnRows += 1;
      continue;
    }
    if (rawShipmentDate === '' || rawShipmentDate == null) {
      skippedRows += 1;
      missingDateRows += 1;
      continue;
    }

    let shipmentDate;
    try {
      shipmentDate = parseDate(rawShipmentDate);
    } catch (error) {
      throw new Error(`Dòng ${rowIndex + 1}: ${error.message}`);
    }

    const quantityCell =
      worksheet[XLSX.utils.encode_cell({r: rowIndex, c: quantityColumn})];
    const quantity = parseQuantity(rawQuantity);
    if (quantity == null && quantityCell && quantityCell.f) {
      throw new Error(
        `Dòng ${rowIndex + 1}: công thức SHIPPING QTY chưa có giá trị tính sẵn; hãy mở và lưu lại file trong Excel rồi thử lại.`,
      );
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
let workerRequestSeq = 0;
const pendingWorkerRequests = new Map();

function getShipmentWorker() {
  if (typeof Worker === 'undefined') return null;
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
      pendingWorkerRequests.forEach((pending) => {
        pending.reject(new Error('Lỗi luồng nền khi đọc file Shipment.'));
      });
      pendingWorkerRequests.clear();
      worker.terminate();
      if (sharedWorker === worker) sharedWorker = null;
    };
    sharedWorker = worker;
    return worker;
  } catch {
    return null;
  }
}

export async function parseShipmentWorkbookAsync(
  arrayBuffer,
  configuredColumnNames = DEFAULT_SHIPMENT_COLUMN_CONFIG,
) {
  const worker = getShipmentWorker();
  if (!worker) {
    // Fallback if Web Workers are unavailable; yield once so loading UI can paint
    await new Promise((resolve) => setTimeout(resolve, 0));
    return parseShipmentWorkbook(arrayBuffer, configuredColumnNames);
  }
  return new Promise((resolve, reject) => {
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
}
