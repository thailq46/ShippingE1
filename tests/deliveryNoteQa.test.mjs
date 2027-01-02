import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import esbuild from 'esbuild';
import React from 'react';
import {renderToStaticMarkup} from 'react-dom/server';
import * as XLSX from 'xlsx';
import {DELIVERY_NOTE_LAYOUTS} from '../src/constants/carriers.js';
import {parseShipmentWorkbook} from '../src/services/shipmentImporter.js';
import {
  applyShipmentIndexToTrips,
  buildShipmentIndex,
  computeModelTotalsForTrip,
} from '../src/services/shipmentMatcher.js';
import {
  mergeBackupData,
  parseTemplatesBackupFile,
} from '../src/services/templateBackup.js';
import {
  parseTruckDetails,
  parseTruckInfoWorkbook,
} from '../src/services/truckInfoImporter.js';
import {
  dateFromInputValue,
  dateToInputValue,
  escapeHtml,
  getOperationCellStyleObject,
  hslToHex,
  mixColor,
  parseNumeric,
} from '../src/utils/format.js';
import {
  computeDashboardStats,
  getTripMetricLabel,
  getTripMetricValue,
  isTripMatched,
} from '../src/utils/tripMetrics.js';

const ROOT = process.cwd();
const TRUNK_DIR = path.join(ROOT, 'trunk');
const TRUCK_FILE = path.join(TRUNK_DIR, 'Truck.xlsx');
const SHIP_FILES = [
  path.join(TRUNK_DIR, 'CGY4 Shipments 20270105-07-08-09.xlsm'),
  path.join(TRUNK_DIR, 'VN 4CS4 Shipments 202670105-08-09.xlsm'),
  path.join(TRUNK_DIR, 'VN PKK4 Shipments 05-07-08-09Jan.xlsm'),
];

const hasTrunkFiles =
  fs.existsSync(TRUCK_FILE) && SHIP_FILES.every((f) => fs.existsSync(f));

function toArrayBuffer(buf) {
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function makeSheetBuffer(sheetName, aoa, {merges = []} = {}) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  if (merges.length > 0) ws['!merges'] = merges;
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  return toArrayBuffer(XLSX.write(wb, {type: 'buffer', bookType: 'xlsx'}));
}

function extractSingleSheetBuffer(xlsxPath, sheetName) {
  const wb = XLSX.read(fs.readFileSync(xlsxPath), {
    type: 'buffer',
    cellDates: false,
  });
  const ws = wb.Sheets[sheetName];
  assert.ok(ws, `Sheet "${sheetName}" must exist in ${xlsxPath}`);
  const sub = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(sub, ws, sheetName);
  return toArrayBuffer(XLSX.write(sub, {type: 'buffer', bookType: 'xlsx'}));
}

async function loadDeliveryNotePaper() {
  const tmp = path.join(ROOT, '.tmp-delivery-note-paper.test.mjs');
  try {
    await esbuild.build({
      entryPoints: [path.join(ROOT, 'src/components/delivery/DeliveryNotePaper.jsx')],
      bundle: true,
      platform: 'node',
      format: 'esm',
      outfile: tmp,
      packages: 'external',
      jsx: 'automatic',
    });
    const mod = await import(`file:///${tmp.replace(/\\/g, '/')}`);
    return mod.DeliveryNotePaper;
  } finally {
    if (fs.existsSync(tmp)) fs.unlinkSync(tmp);
  }
}

async function loadGetUniqueWorksheetName() {
  const src = fs.readFileSync(
    path.join(ROOT, 'src/services/excelExporter.js'),
    'utf8',
  );
  const match = src.match(/export function getUniqueWorksheetName\([\s\S]*?\n\}/);
  assert.ok(match, 'getUniqueWorksheetName must exist');
  const fnBody = match[0].replace(/^export\s+/, '');
  return new Function(`${fnBody}; return getUniqueWorksheetName;`)();
}

/* ============================================================================
 * 1. REAL TRUNK DATA QA — ALL 3 SHEETS OF Truck.xlsx + 3 SHIPMENT .XLSM FILES
 * ========================================================================== */

test(
  'Real trunk/Truck.xlsx sheet "30.12" (first sheet) parses accurately & matches 7/7 INV with 3 real Shipment files',
  {skip: !hasTrunkFiles},
  async () => {
    const truckRes = parseTruckInfoWorkbook(
      toArrayBuffer(fs.readFileSync(TRUCK_FILE)),
    );
    assert.equal(truckRes.sheetName, '30.12'); // Production contract: always sheet 0
    assert.equal(truckRes.invoiceCount, 7);
    assert.equal(truckRes.trips.length, 1);

    const trip = truckRes.trips[0];
    assert.equal(trip.formType, 'dsv');
    assert.equal(trip.dateStr, '30/12/2026'); // Timezone off-by-one bug fixed!
    assert.equal(trip.timeStr, '13:00');
    assert.equal(trip.sheetTab, '30.12 13H00');
    assert.equal(trip.plate, '29K- 05874');
    assert.equal(trip.driver, 'Trần Văn Thanh');
    assert.equal(trip.phone, '0365884279');
    assert.equal(trip.driverId, '001085007935');
    assert.equal(trip.totalPalletExpected, 7);
    assert.equal(trip.sourceTotalAvailable, true);
    assert.equal(getTripMetricValue(trip), 7);

    // Cross-match with all 3 real Shipment files in trunk/
    const parsedShip = [];
    for (const f of SHIP_FILES) {
      parsedShip.push(await parseShipmentWorkbook(toArrayBuffer(fs.readFileSync(f))));
    }
    const index = buildShipmentIndex(parsedShip);
    const matched = applyShipmentIndexToTrips(truckRes.trips, index);
    assert.equal(matched.matchedInvoices, 7);
    assert.equal(matched.totalInvoices, 7);

    const byInv = Object.fromEntries(matched.trips[0].rows.map((r) => [r.inv, r]));
    assert.equal(byInv['86830065'].pn, 'GA12068-GB');
    assert.equal(byInv['86830065'].qty, '130');
    assert.equal(byInv['86830066'].pn, 'GA12072-GB');
    assert.equal(byInv['86830066'].qty, '130');
    assert.equal(byInv['86830040'].pn, 'GA10870-GB');
    assert.equal(byInv['86830040'].qty, '220');
    assert.equal(byInv['86830042'].pn, 'GA11815-GB');
    assert.equal(byInv['86830042'].qty, '80');
    assert.equal(byInv['86830020'].pn, 'GA12134-GB');
    assert.equal(byInv['86830020'].qty, '340');
    assert.equal(byInv['86830021'].pn, 'GA12135-GB');
    assert.equal(byInv['86830021'].qty, '540');
    assert.equal(byInv['86830023'].pn, 'GA12136-GB');
    assert.equal(byInv['86830023'].qty, '170');

    // Model totals for selected date
    const modelTotals = computeModelTotalsForTrip(matched.trips, trip.id);
    assert.deepEqual(modelTotals, [
      {model: '4CS4', quantity: 300, missingModel: false},
      {model: 'CGY4', quantity: 1050, missingModel: false},
      {model: 'PKK4', quantity: 260, missingModel: false},
    ]);
  },
);

test(
  'Real trunk/Truck.xlsx sheet "26.12" (100 INV, 9 trips, 158 PL, 22 merges) reconciles 100%',
  {skip: !hasTrunkFiles},
  () => {
    const ab = extractSingleSheetBuffer(TRUCK_FILE, '26.12');
    const res = parseTruckInfoWorkbook(ab);
    assert.equal(res.invoiceCount, 100);
    assert.equal(res.trips.length, 9);

    let totalPl = 0;
    for (const trip of res.trips) {
      assert.equal(trip.dateStr, '26/12/2026');
      const calcPl = getTripMetricValue(trip);
      assert.equal(calcPl, trip.totalPalletExpected, `Pallet mismatch on ${trip.id}`);
      totalPl += calcPl;
    }
    assert.equal(totalPl, 158);

    // Check extracted truck details on the 3 trips that contain Truck info
    assert.deepEqual(
      {
        plate: res.trips[0].plate,
        driver: res.trips[0].driver,
        phone: res.trips[0].phone,
        driverId: res.trips[0].driverId,
        seal: res.trips[0].seal,
      },
      {
        plate: '29E-66260',
        driver: 'Tày Công Tuấn',
        phone: '0328882333',
        driverId: '008091002419',
        seal: 'S01741- S01742- S01743- S01744',
      },
    );
    assert.deepEqual(
      {
        plate: res.trips[1].plate,
        driver: res.trips[1].driver,
        phone: res.trips[1].phone,
        driverId: res.trips[1].driverId,
        seal: res.trips[1].seal,
      },
      {
        plate: '29E66253',
        driver: 'Ngô Văn Tùng',
        phone: '0974466507',
        driverId: '001096043896',
        seal: 'S01719- S01769- S01770- S01720',
      },
    );
    assert.deepEqual(
      {
        plate: res.trips[2].plate,
        driver: res.trips[2].driver,
        phone: res.trips[2].phone,
        driverId: res.trips[2].driverId,
        seal: res.trips[2].seal,
      },
      {
        plate: '29LD05732',
        driver: 'Đặng Văn Dũng',
        phone: '0986 755 631',
        driverId: '001083012216',
        seal: 'NXVN01413/01418/01420',
      },
    );
  },
);

test(
  'Real trunk/Truck.xlsx sheet "Trunk" (single-line combined Truck info) parses every field cleanly',
  {skip: !hasTrunkFiles},
  () => {
    const ab = extractSingleSheetBuffer(TRUCK_FILE, 'Trunk');
    const res = parseTruckInfoWorkbook(ab);
    assert.equal(res.invoiceCount, 2);
    assert.equal(res.trips.length, 1);

    const trip = res.trips[0];
    assert.equal(trip.formType, 'nippon');
    assert.equal(trip.dateStr, '29/12/2026');
    assert.equal(trip.timeStr, '10:00');
    assert.equal(trip.totalPalletExpected, 4);
    assert.equal(trip.plate, '52LD2313');
    assert.equal(trip.driver, 'Bùi Anh Dũng');
    assert.equal(trip.phone, '0989 792 750');
    assert.equal(trip.driverId, '026081003634');
    assert.equal(trip.seal, 'NXVN01229');
  },
);

/* ============================================================================
 * 2. TRUCK INFO EDGE CASES & parseTruckDetails MATRIX
 * ========================================================================== */

test('parseTruckDetails handles multi-line, single-line, prefixes, +84 phone & explicit truckNo override', () => {
  const fromTruckNo = parseTruckDetails(
    'Name: Nguyễn Văn A\nBiển số xe: 29H-12345\nTEL: +84 912 345 678\nCMND: 012345678\nSeal: SL-999',
    '30A-99999',
  );
  assert.equal(fromTruckNo.plate, '30A-99999');
  assert.equal(fromTruckNo.driver, 'Nguyễn Văn A');
  assert.equal(fromTruckNo.phone, '+84 912 345 678');
  assert.equal(fromTruckNo.driverId, '012345678');
  assert.equal(fromTruckNo.seal, 'SL-999');

  const empty = parseTruckDetails('', '');
  assert.deepEqual(empty, {plate: '', driver: '', phone: '', driverId: '', seal: ''});
});

test('parseTruckInfoWorkbook supports all 6 carriers, AM/PM times, merges & rejects invalid inputs', () => {
  const header = ['Ship Date', 'Project', 'INV', 'Pallet qty', 'Forwarder', 'Pick up time', 'TOTAL PALET'];
  const buf = makeSheetBuffer('Sheet1', [
    header,
    ['2027-01-05', 'P1', 'INV1', 1, 'Nippon Express', '12:30AM', 1],
    ['2027-01-05', 'P1', 'INV2', 1, 'DGF', '12:30PM', 1],
    ['2027-01-05', 'P1', 'INV3', 1, 'DSV', '02:15PM', 1],
    ['2027-01-05', 'P1', 'INV4', 1, 'JUSDA Express', '14:00', 1],
    ['2027-01-05', 'P1', 'INV5', 1, 'FedEx', '15:00', 1],
    ['2027-01-05', 'P1', 'INV6', 1, 'DHL Express', '16:00', 1],
  ]);
  const res = parseTruckInfoWorkbook(buf);
  assert.equal(res.trips.length, 6);
  assert.deepEqual(
    res.trips.map((t) => t.formType),
    ['nippon', 'dgf', 'dsv', 'jusda', 'itl', 'dhl'],
  );
  assert.deepEqual(
    res.trips.map((t) => t.timeStr),
    ['00:30', '12:30', '14:15', '14:00', '15:00', '16:00'],
  );

  // Unsupported forwarder
  assert.throws(
    () =>
      parseTruckInfoWorkbook(
        makeSheetBuffer('S1', [header, ['2027-01-05', 'P', 'I1', 1, 'UnknownCo', '09:00', 1]]),
      ),
    /chưa có mẫu biên bản/,
  );

  // Invalid time
  assert.throws(
    () =>
      parseTruckInfoWorkbook(
        makeSheetBuffer('S1', [header, ['2027-01-05', 'P', 'I1', 1, 'DSV', '25:99', 1]]),
      ),
    /Dòng 2:.*không hợp lệ/,
  );

  // Missing header
  assert.throws(
    () => parseTruckInfoWorkbook(makeSheetBuffer('S1', [['Foo', 'Bar']])),
    /Không tìm thấy hàng tiêu đề/,
  );

  // Empty invoice rows
  assert.throws(
    () => parseTruckInfoWorkbook(makeSheetBuffer('S1', [header, ['', '', '', '', '', '', '']])),
    /Không tìm thấy dòng INV/,
  );

  // Merge boundary splits trips with identical forwarder & pickup time
  const mergedBuf = makeSheetBuffer(
    'S1',
    [
      header,
      ['2027-01-05', 'P1', 'INV1', 1, 'DSV', '09:00', 2],
      ['', '', 'INV2', 1, '', '', ''],
      ['', '', 'INV3', 1, '', '', 2],
      ['', '', 'INV4', 1, '', '', ''],
    ],
    {
      merges: [
        {s: {r: 1, c: 6}, e: {r: 2, c: 6}},
        {s: {r: 3, c: 6}, e: {r: 4, c: 6}},
      ],
    },
  );
  const mergedRes = parseTruckInfoWorkbook(mergedBuf);
  assert.equal(mergedRes.trips.length, 2);
  assert.equal(mergedRes.trips[0].rows.length, 2);
  assert.equal(mergedRes.trips[1].rows.length, 2);
});

/* ============================================================================
 * 3. SHIPMENT MATCHER EDGE CASES
 * ========================================================================== */

test('shipmentMatcher merges multi-file items, expands multi-SKU DN, handles missing model & clears stale data', () => {
  const index = buildShipmentIndex([
    {
      items: [
        {dn: 'INV-1', dnKey: 'INV-1', shipmentDate: '05/01/2027', shipmentDateKey: '05/01/2027', gpn: 'SKU-A', gpnKey: 'SKU-A', qty: 100},
        {dn: 'INV-1', dnKey: 'INV-1', shipmentDate: '05/01/2027', shipmentDateKey: '05/01/2027', gpn: 'SKU-B', gpnKey: 'SKU-B', qty: 50},
      ],
    },
    {
      items: [
        {dn: 'INV-1', dnKey: 'INV-1', shipmentDate: '05/01/2027', shipmentDateKey: '05/01/2027', gpn: 'SKU-A', gpnKey: 'SKU-A', qty: 25},
      ],
    },
  ]);

  const trips = [
    {
      id: 't1',
      dateStr: '05/01/2027',
      rows: [
        {dnn: ' inv-1 ', inv: 'inv-1', loose: 'CGY4', pn: 'OLD', qty: '999'},
        {dnn: 'UNMATCHED', inv: 'UNMATCHED', loose: '', pn: 'STALE', qty: '888'},
      ],
    },
    {
      id: 't2',
      dateStr: '06/01/2027',
      rows: [{dnn: 'INV-1', inv: 'INV-1', loose: '4CS4', shipmentItems: [{pn: 'SKU-X', qty: 777}]}],
    },
  ];

  const res = applyShipmentIndexToTrips(trips, index);
  assert.equal(res.matchedInvoices, 1);
  assert.equal(res.totalInvoices, 3);

  // Multi-SKU row keeps all items and clears single-item pn/qty
  const r0 = res.trips[0].rows[0];
  assert.equal(r0.shipmentItems.length, 2);
  assert.deepEqual(r0.shipmentItems, [
    {pn: 'SKU-A', qty: 125},
    {pn: 'SKU-B', qty: 50},
  ]);
  assert.equal(r0.pn, '');
  assert.equal(r0.qty, '');

  // Unmatched row clears stale values
  const r1 = res.trips[0].rows[1];
  assert.equal(r1.shipmentItems.length, 0);
  assert.equal(r1.pn, '');
  assert.equal(r1.qty, '');

  // Date scoping in computeModelTotalsForTrip (excludes t2 on 06/01/2027)
  const totals = computeModelTotalsForTrip(res.trips, 't1');
  assert.deepEqual(totals, [{model: 'CGY4', quantity: 175, missingModel: false}]);

  // Missing model label bucket
  const missingModelTotals = computeModelTotalsForTrip(
    [{id: 't3', dateStr: '05/01/2027', rows: [{loose: '', shipmentItems: [{pn: 'S', qty: 10}]}]}],
    't3',
  );
  assert.equal(missingModelTotals[0].missingModel, true);
  assert.equal(missingModelTotals[0].quantity, 10);
});

/* ============================================================================
 * 4. DELIVERY NOTE PAPER RENDERING (ALL 6 LAYOUTS + DUPLICATE CUSTOM KEYS)
 * ========================================================================== */

test('DeliveryNotePaper renders exact column counts on all 6 carrier layouts, multi-SKU rows & duplicate custom keys', async () => {
  const DeliveryNotePaper = await loadDeliveryNotePaper();
  const paperSrc = fs.readFileSync(
    path.join(ROOT, 'src/components/delivery/DeliveryNotePaper.jsx'),
    'utf8',
  );
  assert.match(paperSrc, /key=\{`\$\{column\.key\}-\$\{cIdx\}`\}/);

  // Test all 6 built-in layouts
  for (const [formType, layout] of Object.entries(DELIVERY_NOTE_LAYOUTS)) {
    const trip = {
      id: `t-${formType}`,
      formType,
      forwarder: formType.toUpperCase(),
      dateStr: '30/12/2026',
      timeStr: '13:00',
      unitLabel: '3 Pallet',
      rows: [
        {
          no: 1,
          dnn: '86830020',
          plts: '1',
          box: '10',
          loose: 'CGY4',
          gps: '1',
          inv: '86830020',
          ticket: '142812',
          cdsNo: 'CDS1',
          trackingNo: 'TRK1',
          truckNo: '29K-05874',
          shipmentItems: [
            {pn: 'GA12134-GB', qty: 340},
            {pn: 'GA12135-GB', qty: 120},
          ],
        },
        {
          no: 2,
          dnn: '86830021',
          plts: '2',
          box: '5',
          loose: '4CS4',
          gps: '',
          inv: '86830021',
          ticket: '142813',
          shipmentItems: [{pn: 'GA10870-GB', qty: 220}],
        },
      ],
    };

    const html = renderToStaticMarkup(
      React.createElement(DeliveryNotePaper, {trip, selectedCells: []}),
    );
    const gridRows = html.match(/<tr class="dn-grid-row">.*?<\/tr>/g) || [];
    assert.equal(gridRows.length, 3, `${formType}: expected 3 expanded rows`);
    gridRows.forEach((trHtml, idx) => {
      const tdCount = (trHtml.match(/<td[^>]*>/g) || []).length;
      assert.equal(
        tdCount,
        layout.columns.length,
        `${formType} row ${idx + 1}: td count ${tdCount} !== ${layout.columns.length}`,
      );
    });
  }

  // Test duplicate `custom` column keys in template layoutOverride
  const customLayout = {
    ...DELIVERY_NOTE_LAYOUTS.dsv,
    columns: [
      {key: 'no', label: 'No.'},
      {key: 'custom', label: 'Custom A'},
      {key: 'custom', label: 'Custom B'},
      {key: 'inv', label: 'Invoice'},
      {key: 'qty', label: 'Qty'},
    ],
    widths: [10, 20, 20, 25, 25],
    quantityCells: [
      {type: 'label', span: 3},
      {type: 'unit', span: 1},
      {type: 'weight', span: 1},
    ],
    attachmentLabelSpan: 3,
    attachmentOptionSpan: 1,
  };
  const customHtml = renderToStaticMarkup(
    React.createElement(DeliveryNotePaper, {
      trip: {
        id: 't-custom',
        formType: 'dsv',
        forwarder: 'DSV',
        dateStr: '30/12/2026',
        rows: [{inv: '86830020', shipmentItems: [{pn: 'GA1', qty: 340}]}],
      },
      layoutOverride: customLayout,
      selectedCells: [],
    }),
  );
  const customRow = (customHtml.match(/<tr class="dn-grid-row">.*?<\/tr>/g) || [])[0];
  assert.equal((customRow.match(/<td[^>]*>/g) || []).length, 5);
});

/* ============================================================================
 * 5. FORMAT, TRIP METRICS, TEMPLATE BACKUP & WORKSHEET NAME SANITIZATION
 * ========================================================================== */

test('format.js & tripMetrics.js handle formatting, XSS escaping, color helpers & dashboard stats', () => {
  assert.equal(parseNumeric('1,250'), 1250);
  assert.equal(parseNumeric(''), 0);
  assert.equal(dateToInputValue('30/12/2026'), '2026-12-30');
  assert.equal(dateFromInputValue('2026-12-30'), '30/12/2026');
  assert.equal(escapeHtml('<img src="x" onerror=\'a\'>&'), '&lt;img src=&quot;x&quot; onerror=&#39;a&#39;&gt;&amp;');
  assert.equal(mixColor('#000000', 1), '#FFFFFF');
  assert.equal(hslToHex(0, 1, 0.5), '#FF0000');

  const style = getOperationCellStyleObject(
    {operationFormatting: {'plate-1': {bold: true, italic: false, fontSize: 14, fillColor: '#FFF'}}},
    'plate-1',
  );
  assert.deepEqual(style, {fontSize: '14px', fontWeight: 700, fontStyle: 'normal', backgroundColor: '#FFF'});

  const trips = [
    {
      id: 't1',
      forwarder: 'DSV',
      formType: 'dsv',
      metricKey: 'plts',
      metricLabel: 'Pallet',
      rows: [{plts: '3', shipmentItems: [{pn: 'A', qty: 100}]}],
      warehouseSigner: 'Thai',
    },
    {
      id: 't2',
      forwarder: 'DGF',
      formType: 'dgf',
      isBlank: true,
      rows: [{plts: '5'}],
    },
  ];
  assert.equal(getTripMetricValue(trips[0]), 3);
  assert.equal(getTripMetricValue(trips[1]), 0);
  assert.equal(getTripMetricLabel(trips[0]), 'Pallet');
  assert.equal(isTripMatched(trips[0]), true);
  assert.equal(isTripMatched(trips[1]), false);

  const stats = computeDashboardStats(trips, [{rows: 100}], [], null);
  assert.equal(stats.totalTrips, 2);
  assert.equal(stats.matchedTrips, 1);
  assert.equal(stats.progressPct, 50);
  assert.equal(stats.signedTrips, 1);
  assert.equal(stats.totalShipmentRows, 100);
});

test('templateBackup.js validates JSON backup & merges without losing existing data', async () => {
  await assert.rejects(() => parseTemplatesBackupFile(null), /Chưa chọn file/);
  await assert.rejects(
    () => parseTemplatesBackupFile({text: async () => '{bad json'}),
    /không đúng định dạng JSON/,
  );
  await assert.rejects(
    () => parseTemplatesBackupFile({text: async () => JSON.stringify({families: [], versions: []})}),
    /Cấu trúc JSON không hợp lệ/,
  );
  await assert.rejects(
    () =>
      parseTemplatesBackupFile({
        text: async () => JSON.stringify({families: [{familyId: 'f1'}], versions: []}),
      }),
    /thiếu familyId hoặc name/,
  );

  const parsed = await parseTemplatesBackupFile({
    text: async () =>
      JSON.stringify({
        families: [{familyId: 'dsv', name: 'DSV', latestVersion: 3}],
        versions: [{versionId: 'v3', familyId: 'dsv', schema: {columns: []}, rawFile: 'STRIP_ME'}],
      }),
  });
  assert.equal(parsed.versions[0].rawFile, null);

  const merged = mergeBackupData(
    [{familyId: 'dsv', name: 'DSV', latestVersion: 1}],
    [{versionId: 'v1', familyId: 'dsv', schema: {}}],
    parsed,
  );
  assert.equal(merged.addedFamilies, 0);
  assert.equal(merged.addedVersions, 1);
  assert.equal(merged.families[0].latestVersion, 3);
  assert.equal(merged.versions.length, 2);
});

test('excelExporter getUniqueWorksheetName sanitizes illegal chars, truncates to 31 & deduplicates', async () => {
  const getUniqueWorksheetName = await loadGetUniqueWorksheetName();
  const used = new Set();
  assert.equal(getUniqueWorksheetName('30/12:13*00?[]\\', used), '30 12 13 00');
  const longName = 'A'.repeat(40);
  const first = getUniqueWorksheetName(longName, used);
  const second = getUniqueWorksheetName(longName, used);
  const third = getUniqueWorksheetName(longName.toLowerCase(), used);
  assert.equal(first.length, 31);
  assert.equal(second.length, 31);
  assert.ok(second.endsWith(' (2)'));
  assert.ok(third.endsWith(' (3)'));
  assert.equal(getUniqueWorksheetName('', used), 'Sheet');
});
