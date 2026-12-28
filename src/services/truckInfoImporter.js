import * as XLSX from 'xlsx';
import {FORM_METADATA} from '../constants/carriers';

const columnAliases = {
  date: ['shipdate', 'date'],
  project: ['project'],
  invoice: ['inv', 'invoice', 'dnn'],
  gpsQty: ['gpsqty'],
  gpsType: ['gpstype'],
  bookingNo: ['bookingno'],
  cartonQty: ['cartonqty', 'boxqty'],
  palletQty: ['palletqty', 'plts'],
  destWh: ['destwh'],
  destCountry: ['destcountry'],
  forwarder: ['forwarder', 'fowarder', 'carrier'],
  truckNo: ['truckno', 'licenseplate', 'trucknumber'],
  truckInfo: ['truckinfo', 'truckdetails'],
  ticket: ['ticket', 'movementticket'],
  pickupTime: ['pickuptime'],
  totalPallet: ['totalpalet', 'totalpallet', 'totalpallets'],
  routing: ['routing'],
  freight: ['freight'],
};

const fillDownColumns = [
  'date',
  'project',
  'destWh',
  'destCountry',
  'forwarder',
  'truckNo',
  'truckInfo',
  'ticket',
  'pickupTime',
  'totalPallet',
  'routing',
  'freight',
];

function text(value) {
  return value == null ? '' : String(value).trim();
}

function pad(value) {
  return String(value).padStart(2, '0');
}

function normalizeHeader(value) {
  return text(value)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function findHeaderRow(rows) {
  const required = ['date', 'invoice', 'forwarder', 'pickupTime'];
  const searchEnd = Math.min(rows.length, 20);
  for (let rowIndex = 0; rowIndex < searchEnd; rowIndex += 1) {
    const headers = rows[rowIndex].map(normalizeHeader);
    const hasRequiredHeaders = required.every((key) =>
      columnAliases[key].some((alias) => headers.includes(alias)),
    );
    if (hasRequiredHeaders) return rowIndex;
  }
  throw new Error(
    'Không tìm thấy hàng tiêu đề gồm Ship Date, INV, Forwarder và Pick up time trong 20 dòng đầu.',
  );
}

function findColumnIndices(headers) {
  const normalized = headers.map(normalizeHeader);
  return Object.fromEntries(
    Object.entries(columnAliases).map(([key, aliases]) => [
      key,
      normalized.findIndex((header) => aliases.includes(header)),
    ]),
  );
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${pad(value.getDate())}/${pad(value.getMonth() + 1)}/${value.getFullYear()}`;
  }
  const raw = text(value);
  if (!raw) return '';

  if (/^\d+(?:\.\d+)?$/.test(raw)) {
    const serial = Number(raw);
    const parts = XLSX.SSF.parse_date_code(serial);
    if (parts && parts.y && parts.m && parts.d) {
      return `${pad(parts.d)}/${pad(parts.m)}/${parts.y}`;
    }
  }

  const isoDate = raw.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (isoDate) return `${pad(isoDate[3])}/${pad(isoDate[2])}/${isoDate[1]}`;

  const numericDate = raw.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (numericDate) {
    let day = Number(numericDate[1]);
    let month = Number(numericDate[2]);
    if (day <= 12 && month > 12) {
      [day, month] = [month, day];
    }
    if (day > 31 || month > 12 || day === 0 || month === 0) {
      throw new Error(`Ngày "${raw}" không hợp lệ.`);
    }
    return `${pad(day)}/${pad(month)}/${numericDate[3]}`;
  }

  const namedDate = raw.match(/^(\d{1,2})[-/\s.]([a-z]{3,})[-/\s.](\d{4})$/i);
  if (namedDate) {
    const month = new Date(`${namedDate[2]} 1, 2000`).getMonth() + 1;
    if (month >= 1 && month <= 12) {
      return `${pad(namedDate[1])}/${pad(month)}/${namedDate[3]}`;
    }
  }

  throw new Error(`Không nhận dạng được ngày "${raw}".`);
}

function parseTime(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${pad(value.getHours())}:${pad(value.getMinutes())}`;
  }
  const raw = text(value);
  if (!raw) return '';

  if (/^\d+(?:\.\d+)?$/.test(raw)) {
    const serial = Number(raw);
    const parts = XLSX.SSF.parse_date_code(serial);
    if (parts && parts.H != null && parts.M != null) {
      return `${pad(parts.H)}:${pad(parts.M)}`;
    }
  }

  const match = raw.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i);
  if (!match) throw new Error(`Không nhận dạng được giờ "${raw}".`);
  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const meridiem = (match[3] || '').toUpperCase();
  if (minutes > 59 || hours > 23) {
    throw new Error(`Giờ "${raw}" không hợp lệ.`);
  }
  if (meridiem === 'PM' && hours < 12) hours += 12;
  if (meridiem === 'AM' && hours === 12) hours = 0;
  return `${pad(hours)}:${pad(minutes)}`;
}

function parseNumber(value) {
  const raw = text(value).replace(/[,\s]/g, '');
  if (!raw) return null;
  const number = Number(raw);
  return Number.isFinite(number) ? number : null;
}

function formTypeForForwarder(value) {
  const name = normalizeHeader(value);
  if (name.includes('nippon')) return 'nippon';
  if (name.includes('dgf')) return 'dgf';
  if (name.includes('dsv')) return 'dsv';
  if (name.includes('jusda')) return 'jusda';
  if (name.includes('itl') || name.includes('fedex')) return 'itl';
  if (name.includes('dhl')) return 'dhl';
  return null;
}

function normalizeTripGroupValue(key, value) {
  if (!value) return '';
  try {
    if (key === 'date') return parseDate(value);
    if (key === 'pickupTime') return parseTime(value);
  } catch {
    return normalizeHeader(value);
  }
  return formTypeForForwarder(value) || normalizeHeader(value);
}

function extractLabeledValue(segments, labelPattern) {
  const line = segments.find((segment) => labelPattern.test(segment));
  if (!line) return '';
  return line
    .replace(labelPattern, '')
    .replace(/^[\s:：-]+/, '')
    .trim();
}

function parseTruckDetails(truckInfo, truckNo) {
  const segments = text(truckInfo)
    .split(/[|\r\n]+/)
    .map((segment) => segment.trim())
    .filter(Boolean);
  const vehicleSegment = segments.find((segment) =>
    /(?:\d+(?:[.,]\d+)?\s*T\b|\b\d{2,3}[A-Z]{1,2}\s*[- ]?\s*\d{4,5}\b)/i.test(
      segment,
    ),
  );
  const plateFromInfo = vehicleSegment
    ? vehicleSegment.replace(/^\s*\d+(?:[.,]\d+)?\s*T\s*/i, '').trim()
    : '';
  const idPattern = /\b(?:CMT|CMND|DRIVER\s*ID|ID)\b/i;
  const sealPattern = /\bSEAL\b/i;
  const phonePattern = /\b(?:\+?84|0)[\d\s.-]{7,15}\b/;
  const phoneSegment = segments.find(
    (segment) =>
      !idPattern.test(segment) &&
      !sealPattern.test(segment) &&
      phonePattern.test(segment),
  );
  const driverName =
    segments.find(
      (segment) =>
        segment !== vehicleSegment &&
        segment !== phoneSegment &&
        !idPattern.test(segment) &&
        !sealPattern.test(segment) &&
        !phonePattern.test(segment),
    ) || '';

  return {
    plate: text(truckNo) || plateFromInfo,
    driver: driverName,
    phone: phoneSegment ? phoneSegment.match(phonePattern)[0].trim() : '',
    driverId: extractLabeledValue(segments, idPattern),
    seal: extractLabeledValue(segments, sealPattern),
  };
}

function formatSheetTab(dateStr, timeStr) {
  const [day, month] = dateStr.split('/');
  const datePart = day && month ? `${Number(day)}.${Number(month)}` : '';
  const timePart = timeStr ? ` ${timeStr.replace(':', 'H')}` : '';
  return `${datePart}${timePart}`.trim();
}

export function parseTruckInfoWorkbook(arrayBuffer) {
  const workbook = XLSX.read(arrayBuffer, {
    type: 'array',
    cellDates: true,
  });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) throw new Error('File Excel không có sheet nào.');

  const worksheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: true,
    defval: '',
    blankrows: false,
  });
  if (rows.length === 0) throw new Error('Sheet đầu tiên đang trống.');

  const headerRowIndex = findHeaderRow(rows);
  const columnIndices = findColumnIndices(rows[headerRowIndex]);
  const lastValues = Object.create(null);
  const groupingColumns = ['date', 'forwarder', 'pickupTime'];
  let lastGroupValues = null;
  const groups = new Map();
  let invoiceCount = 0;

  for (let rowIndex = headerRowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex];
    const values = Object.fromEntries(
      Object.entries(columnIndices).map(([key, columnIndex]) => [
        key,
        columnIndex < 0
          ? ''
          : key === 'date' || key === 'pickupTime'
            ? row[columnIndex] || ''
            : text(row[columnIndex]),
      ]),
    );

    const startsNewTrip =
      lastGroupValues &&
      groupingColumns.some(
        (key) =>
          values[key] &&
          normalizeTripGroupValue(key, values[key]) !==
            normalizeTripGroupValue(key, lastGroupValues[key]),
      );
    if (startsNewTrip) {
      fillDownColumns
        .filter((key) => !groupingColumns.includes(key))
        .forEach((key) => delete lastValues[key]);
    }

    groupingColumns.forEach((key) => {
      if (values[key]) lastValues[key] = values[key];
      else values[key] = lastValues[key] || '';
    });
    lastGroupValues = Object.fromEntries(
      groupingColumns.map((key) => [key, values[key]]),
    );

    fillDownColumns.forEach((key) => {
      if (groupingColumns.includes(key)) return;
      if (values[key]) lastValues[key] = values[key];
      else values[key] = lastValues[key] || '';
    });
    if (!values.invoice) continue;

    const excelRow = rowIndex + 1;
    if (!values.date) {
      throw new Error(
        `Dòng ${excelRow}: thiếu Ship Date cho INV ${values.invoice}.`,
      );
    }
    if (!values.forwarder) {
      throw new Error(
        `Dòng ${excelRow}: thiếu Forwarder cho INV ${values.invoice}.`,
      );
    }
    const formType = formTypeForForwarder(values.forwarder);
    if (!formType) {
      throw new Error(
        `Dòng ${excelRow}: hãng "${values.forwarder}" chưa có mẫu biên bản được hỗ trợ.`,
      );
    }

    let dateStr;
    let timeStr;
    try {
      dateStr = parseDate(values.date);
      timeStr = parseTime(values.pickupTime);
    } catch (error) {
      throw new Error(`Dòng ${excelRow}: ${error.message}`);
    }
    if (!dateStr) {
      throw new Error(`Dòng ${excelRow}: không có ngày hợp lệ.`);
    }

    const metadata = FORM_METADATA[formType];
    const groupKey = [
      normalizeHeader(metadata.forwarder),
      dateStr,
      timeStr,
    ].join('\u001f');
    let group = groups.get(groupKey);
    if (!group) {
      group = {
        trip: {
          id: `trip-${formType}-${groups.size + 1}`,
          forwarder: metadata.forwarder,
          displayForwarder: metadata.displayForwarder,
          templateFile: metadata.templateFile,
          signatureCarrier: metadata.signatureCarrier,
          formType,
          dateStr,
          timeStr,
          sheetTab: formatSheetTab(dateStr, timeStr),
          plate: '',
          driver: '',
          phone: '',
          seal: '',
          driverId: '',
          forwarderAddress: '',
          forwarderPic: '',
          forwarderPhone: '',
          delivererPic: '',
          delivererPhone: '',
          arrivalTime: '',
          loadingTime: '',
          finishTime: '',
          departureTime: '',
          docsAccompanied: '',
          totalPalletExpected: 0,
          unitLabel: '',
          metricKey: 'plts',
          metricLabel: 'Pallet',
          rows: [],
        },
        sourceTotal: null,
      };
      groups.set(groupKey, group);
    }

    const vehicle = parseTruckDetails(values.truckInfo, values.truckNo);
    ['plate', 'driver', 'phone', 'seal', 'driverId'].forEach((key) => {
      if (!group.trip[key] && vehicle[key]) group.trip[key] = vehicle[key];
    });
    const totalPallet = parseNumber(values.totalPallet);
    if (group.sourceTotal == null && totalPallet != null) {
      group.sourceTotal = totalPallet;
    }
    group.trip.rows.push({
      no: group.trip.rows.length + 1,
      dnn: values.invoice,
      plts: values.palletQty,
      box: values.cartonQty,
      loose: values.project,
      gps: values.gpsQty,
      inv: values.invoice,
      ticket: values.ticket,
      pn: '',
      qty: '',
      cdsNo: values.bookingNo,
      item: '',
      trackingNo: values.bookingNo,
      truckNo: values.truckNo,
    });
    invoiceCount += 1;
  }

  const trips = Array.from(groups.values(), ({trip, sourceTotal}) => {
    const calculatedTotal = trip.rows.reduce(
      (sum, row) => sum + (parseNumber(row.plts) || 0),
      0,
    );
    trip.sourceTotalAvailable = sourceTotal != null;
    trip.totalPalletExpected = sourceTotal ?? calculatedTotal;
    trip.unitLabel = calculatedTotal > 0 ? `${calculatedTotal} Pallet` : '';
    return trip;
  });

  if (trips.length === 0) {
    throw new Error('Không tìm thấy dòng INV nào trong sheet đầu tiên.');
  }
  return {trips, invoiceCount, sheetName};
}
