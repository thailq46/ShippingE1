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
    ? vehicleSegment
        .replace(
          /^\s*(?:\d+(?:[.,]\d+)?\s*T|BKS|BSX|BI[EỂ]N\s*S[OỐ])\s*[:：-]?\s*/i,
          '',
        )
        .trim()
    : '';
  const idPattern = /\b(?:CCCD|CMT|CMND|DRIVER\s*ID|ID)\b/i;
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

function buildMergeLookup(worksheet) {
  const merges = worksheet['!merges'] || [];
  const lookup = new Map();
  merges.forEach((range) => {
    const key = `${range.s.r}:${range.s.c}-${range.e.r}:${range.e.c}`;
    for (let r = range.s.r; r <= range.e.r; r += 1) {
      for (let c = range.s.c; c <= range.e.c; c += 1) {
        lookup.set(`${r}:${c}`, {key, range});
      }
    }
  });
  return lookup;
}

function getCellMerge(mergeLookup, sheetRow, sheetCol) {
  if (sheetCol < 0) return null;
  return mergeLookup.get(`${sheetRow}:${sheetCol}`) || null;
}

function isNewMergeBlock(prevMerge, nextMerge, sheetRow, hasRawValue) {
  if (!prevMerge) return false;
  if (nextMerge) return nextMerge.key !== prevMerge.key;
  const isOutsidePrev =
    sheetRow < prevMerge.range.s.r || sheetRow > prevMerge.range.e.r;
  return isOutsidePrev && hasRawValue;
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
  const sheetRange = worksheet['!ref']
    ? XLSX.utils.decode_range(worksheet['!ref'])
    : {s: {r: 0, c: 0}};
  const mergeLookup = buildMergeLookup(worksheet);
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: true,
    defval: '',
    blankrows: true,
  });
  if (rows.length === 0) throw new Error('Sheet đầu tiên đang trống.');

  const headerRowIndex = findHeaderRow(rows);
  const columnIndices = findColumnIndices(rows[headerRowIndex]);
  const lastValues = Object.create(null);
  const groupingColumns = ['date', 'forwarder', 'pickupTime'];
  let lastGroupValues = null;
  const groups = [];
  let activeGroup = null;
  let invoiceCount = 0;

  for (
    let rowIndex = headerRowIndex + 1;
    rowIndex < rows.length;
    rowIndex += 1
  ) {
    const row = rows[rowIndex] || [];
    const sheetRow = sheetRange.s.r + rowIndex;
    const rawValues = Object.fromEntries(
      Object.entries(columnIndices).map(([key, columnIndex]) => [
        key,
        columnIndex < 0
          ? ''
          : key === 'date' || key === 'pickupTime'
            ? row[columnIndex] || ''
            : text(row[columnIndex]),
      ]),
    );

    const rowMerges = {
      pickupTime: getCellMerge(
        mergeLookup,
        sheetRow,
        sheetRange.s.c + columnIndices.pickupTime,
      ),
      totalPallet: getCellMerge(
        mergeLookup,
        sheetRow,
        sheetRange.s.c + columnIndices.totalPallet,
      ),
      truckNo: getCellMerge(
        mergeLookup,
        sheetRow,
        sheetRange.s.c + columnIndices.truckNo,
      ),
      truckInfo: getCellMerge(
        mergeLookup,
        sheetRow,
        sheetRange.s.c + columnIndices.truckInfo,
      ),
    };

    if (!rawValues.invoice) {
      groupingColumns.forEach((key) => {
        if (rawValues[key]) lastValues[key] = rawValues[key];
      });
      continue;
    }

    const rawTotalPallet = parseNumber(rawValues.totalPallet);
    const rawTruckNoNorm = normalizeHeader(rawValues.truckNo);
    const rawTruckInfoNorm = normalizeHeader(rawValues.truckInfo);

    const groupFieldChanged =
      lastGroupValues &&
      groupingColumns.some(
        (key) =>
          rawValues[key] &&
          normalizeTripGroupValue(key, rawValues[key]) !==
            normalizeTripGroupValue(key, lastGroupValues[key]),
      );

    const reachedTripPalletTotal =
      activeGroup &&
      activeGroup.sourceTotal != null &&
      activeGroup.sourceTotal > 0 &&
      activeGroup.palletSum + 1e-9 >= activeGroup.sourceTotal;

    const totalPalletChanged =
      activeGroup &&
      rawTotalPallet != null &&
      activeGroup.sourceTotal != null &&
      rawTotalPallet !== activeGroup.sourceTotal;

    const mergeBoundaryCrossed =
      activeGroup &&
      (isNewMergeBlock(
        activeGroup.merges.totalPallet,
        rowMerges.totalPallet,
        sheetRow,
        Boolean(rawValues.totalPallet),
      ) ||
        isNewMergeBlock(
          activeGroup.merges.pickupTime,
          rowMerges.pickupTime,
          sheetRow,
          Boolean(rawValues.pickupTime),
        ) ||
        isNewMergeBlock(
          activeGroup.merges.truckInfo,
          rowMerges.truckInfo,
          sheetRow,
          Boolean(rawValues.truckInfo),
        ) ||
        isNewMergeBlock(
          activeGroup.merges.truckNo,
          rowMerges.truckNo,
          sheetRow,
          Boolean(rawValues.truckNo),
        ));

    const truckChanged =
      activeGroup &&
      ((rawTruckNoNorm &&
        activeGroup.truckNoNorm &&
        rawTruckNoNorm !== activeGroup.truckNoNorm) ||
        (rawTruckInfoNorm &&
          activeGroup.truckInfoNorm &&
          rawTruckInfoNorm !== activeGroup.truckInfoNorm));

    const startsNewTrip =
      !activeGroup ||
      groupFieldChanged ||
      reachedTripPalletTotal ||
      totalPalletChanged ||
      mergeBoundaryCrossed ||
      truckChanged;

    if (startsNewTrip) {
      fillDownColumns
        .filter((key) => !groupingColumns.includes(key))
        .forEach((key) => delete lastValues[key]);
    }

    const values = {...rawValues};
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

    const excelRow = sheetRow + 1;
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
    if (startsNewTrip) {
      activeGroup = {
        trip: {
          id: `trip-${formType}-${groups.length + 1}`,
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
        palletSum: 0,
        truckNoNorm: '',
        truckInfoNorm: '',
        merges: {
          pickupTime: null,
          totalPallet: null,
          truckNo: null,
          truckInfo: null,
        },
      };
      groups.push(activeGroup);
    }

    Object.keys(rowMerges).forEach((key) => {
      if (!activeGroup.merges[key] && rowMerges[key]) {
        activeGroup.merges[key] = rowMerges[key];
      }
    });
    if (!activeGroup.truckNoNorm && rawTruckNoNorm) {
      activeGroup.truckNoNorm = rawTruckNoNorm;
    }
    if (!activeGroup.truckInfoNorm && rawTruckInfoNorm) {
      activeGroup.truckInfoNorm = rawTruckInfoNorm;
    }

    const vehicle = parseTruckDetails(values.truckInfo, values.truckNo);
    ['plate', 'driver', 'phone', 'seal', 'driverId'].forEach((key) => {
      if (!activeGroup.trip[key] && vehicle[key]) {
        activeGroup.trip[key] = vehicle[key];
      }
    });
    const totalPallet = parseNumber(values.totalPallet);
    if (activeGroup.sourceTotal == null && totalPallet != null) {
      activeGroup.sourceTotal = totalPallet;
    }
    activeGroup.palletSum += parseNumber(values.palletQty) || 0;
    activeGroup.trip.rows.push({
      no: activeGroup.trip.rows.length + 1,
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

  const trips = groups.map(({trip, sourceTotal}) => {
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
