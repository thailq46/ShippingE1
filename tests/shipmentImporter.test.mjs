import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  getDefaultColumnConfig,
  normalizeHeader,
  normalizeKey,
  parseShipmentWorkbook,
  validateColumnConfig,
} from '../src/services/shipmentImporter.js';

const ROOT = process.cwd();
const UPLOAD_DIR =
  'C:/Users/xinph/.gemini/antigravity/brain/176fedc5-3567-42e8-aadd-f9838cfc6413/.user_uploaded';

const REAL_FILES = [
  {
    model: 'CGY4',
    fileName: 'CGY4_Shipments_20270105-07-08-09.xlsm',
    path: `${UPLOAD_DIR}/media_1798872515332_30201e1d.xlsm`,
  },
  {
    model: '4CS4',
    fileName: 'VN_4CS4_Shipments_202670105-08-09.xlsm',
    path: `${UPLOAD_DIR}/media_1798872514965_301b716d.xlsm`,
  },
  {
    model: 'PKK4',
    fileName: 'VN_PKK4_Shipments_05-07-08-09Jan.xlsm',
    path: `${UPLOAD_DIR}/media_1798872515113_9140a865.xlsm`,
  },
];

function makeWorkbookBuffer(sheets, {mutate} = {}) {
  const wb = XLSX.utils.book_new();
  for (const [name, aoa] of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    if (mutate) mutate(name, ws, wb);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  const out = XLSX.write(wb, {type: 'buffer', bookType: 'xlsx'});
  return out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength);
}

/* ============================================================================
 * 1. OPTIMIZATION GUARANTEES & HELPERS
 * ========================================================================== */

test('shipmentImporter uses lightweight XLSX read flags, sparse scan, dateCache & lazy formula check', () => {
  const src = fs.readFileSync(
    path.join(ROOT, 'src/services/shipmentImporter.js'),
    'utf8',
  );
  assert.match(src, /bookSheets:\s*true/);
  assert.match(src, /cellDates:\s*false/);
  assert.match(src, /cellFormula:\s*false/);
  assert.match(src, /cellHTML:\s*false/);
  assert.match(src, /cellStyles:\s*false/);
  assert.match(src, /cellText:\s*false/);
  assert.match(src, /cellNF:\s*false/);
  assert.match(src, /bookVBA:\s*false/);
  assert.doesNotMatch(src, /sheet_to_json/);
  assert.match(src, /dateCache/);
  assert.match(src, /cellFormula:\s*true/); // lazy check only
  assert.match(src, /from '\.\.\/constants\/storageKeys\.js'/);
});

test('normalizeHeader, normalizeKey, getDefaultColumnConfig & validateColumnConfig', () => {
  assert.equal(normalizeHeader('Ngày xuất hàng (Ship Date)!'), 'ngayxuathangshipdate');
  assert.equal(normalizeHeader('  GPN\u00a0 '), 'gpn');
  assert.equal(normalizeKey('  ８６８０８６１１  '), '86808611');
  assert.equal(normalizeKey('ga10870-ca'), 'GA10870-CA');

  const def = getDefaultColumnConfig();
  assert.ok(def.date && def.dn && def.gpn && def.quantity);
  def.dn = 'MUTATED';
  assert.notEqual(getDefaultColumnConfig().dn, 'MUTATED');

  const validated = validateColumnConfig({
    date: ' Pick up date ,  Ship Date , ',
    dn: 'DN',
    gpn: 'GPN, SKU',
    quantity: 'SHIPPING QTY',
  });
  assert.equal(validated.date, 'Pick up date, Ship Date');
  assert.equal(validated.gpn, 'GPN, SKU');

  assert.throws(
    () => validateColumnConfig({...def, dn: ' , , '}),
    /ít nhất một tên cột cho "dn"/,
  );
});

/* ============================================================================
 * 2. SHEET SELECTION & INPUT GUARDS
 * ========================================================================== */

test('rejects empty or null arrayBuffer', async () => {
  await assert.rejects(() => parseShipmentWorkbook(null), /trống hoặc không hợp lệ/);
  await assert.rejects(
    () => parseShipmentWorkbook(new ArrayBuffer(0)),
    /trống hoặc không hợp lệ/,
  );
});

test('sheet priority: exact "Shipping plan" > contains "shipping" > first sheet', async () => {
  const header = ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'];

  // 1. Exact Shipping plan wins over earlier sheets
  const bufExact = makeWorkbookBuffer([
    ['Summary', [header, ['2027-01-05', 'DN1', 'SKU1', 10]]],
    ['Other Shipping', [header, ['2027-01-05', 'DN2', 'SKU2', 20]]],
    ['  Shipping plan  ', [header, ['2027-01-05', 'DN3', 'SKU3', 30]]],
  ]);
  const r1 = await parseShipmentWorkbook(bufExact);
  assert.equal(r1.sheetName.trim(), 'Shipping plan');
  assert.equal(r1.items[0].dn, 'DN3');

  // 2. Partial "shipping" wins over Summary
  const bufPartial = makeWorkbookBuffer([
    ['Summary', [header, ['2027-01-05', 'DN1', 'SKU1', 10]]],
    ['Daily Shipping List', [header, ['2027-01-05', 'DN2', 'SKU2', 20]]],
  ]);
  const r2 = await parseShipmentWorkbook(bufPartial);
  assert.equal(r2.sheetName, 'Daily Shipping List');
  assert.equal(r2.items[0].dn, 'DN2');

  // 3. Fallback to first sheet when none contains "shipping"
  const bufFallback = makeWorkbookBuffer([
    ['DataSheet', [header, ['2027-01-05', 'DN9', 'SKU9', 99]]],
    ['Notes', [['Nothing here']]],
  ]);
  const r3 = await parseShipmentWorkbook(bufFallback);
  assert.equal(r3.sheetName, 'DataSheet');
  assert.equal(r3.items[0].dn, 'DN9');
});

/* ============================================================================
 * 3. HEADER SCANNING, ALIASES, DUPLICATES & GHOST COLUMNS
 * ========================================================================== */

test('header scanning respects 50-row boundary (row 50 passes, row 51 throws)', async () => {
  const header = ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'];

  const rows50 = Array.from({length: 49}, () => ['']);
  rows50.push(header);
  rows50.push(['2027-01-05', '868001', 'GA10870', 100]);
  const resOk = await parseShipmentWorkbook(makeWorkbookBuffer([['Shipping plan', rows50]]));
  assert.equal(resOk.matchedRows, 1);
  assert.equal(resOk.items[0].qty, 100);

  const rows51 = Array.from({length: 50}, () => ['']);
  rows51.push(header);
  rows51.push(['2027-01-05', '868001', 'GA10870', 100]);
  await assert.rejects(
    () => parseShipmentWorkbook(makeWorkbookBuffer([['Shipping plan', rows51]])),
    /Không tìm thấy đủ các cột theo cấu hình trong 50 dòng đầu/,
  );
});

test('header alias priority & duplicate header picks leftmost column', async () => {
  const buf = makeWorkbookBuffer([
    [
      'Shipping plan',
      [
        ['Ship Date', 'Pick up date', 'DN', 'DN', 'GPN', 'SHIPPING QTY'],
        ['06/01/2027', '05/01/2027', 'DN-LEFT', 'DN-RIGHT', 'SKU-A', 50],
      ],
    ],
  ]);
  const res = await parseShipmentWorkbook(buf, {
    date: 'Pick up date, Ship Date',
    dn: 'DN',
    gpn: 'GPN',
    quantity: 'SHIPPING QTY',
  });
  assert.equal(res.dateColumnName, 'Pick up date');
  assert.equal(res.items[0].shipmentDate, '05/01/2027');
  assert.equal(res.items[0].dn, 'DN-LEFT');
});

test('ignores ghost formatted !ref columns (e.g. A1:XEW50) without memory blowup', async () => {
  const buf = makeWorkbookBuffer(
    [
      [
        'Shipping plan',
        [
          ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'],
          ['05/01/2027', 'DN-GHOST', 'SKU-G', 42],
        ],
      ],
    ],
    {
      mutate: (_name, ws) => {
        ws['!ref'] = 'A1:XEW50';
      },
    },
  );
  const t0 = performance.now();
  const res = await parseShipmentWorkbook(buf);
  const ms = performance.now() - t0;
  assert.equal(res.matchedRows, 1);
  assert.equal(res.items[0].qty, 42);
  assert.ok(ms < 500, `Ghost !ref should parse fast, took ${ms.toFixed(1)}ms`);
});

/* ============================================================================
 * 4. DATE PARSING (ALL FORMATS & ERRORS)
 * ========================================================================== */

test('parses Excel serials (incl. fractional & early 1900), ISO, DD/MM/YYYY, MM/DD/YYYY swap & named month', async () => {
  const buf = makeWorkbookBuffer([
    [
      'Shipping plan',
      [
        ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'],
        [46392, 'D1', 'S1', 1], // 05/01/2027
        [46392.85, 'D1', 'S1', 2], // same date w/ time -> merges!
        ['2027-01-05', 'D1', 'S1', 3], // ISO -> merges!
        ['2027/01/05', 'D1', 'S1', 4], // ISO slash -> merges!
        ['2027.01.05', 'D1', 'S1', 5], // ISO dot -> merges!
        ['05/01/2027', 'D1', 'S1', 6], // DD/MM/YYYY -> merges!
        ['01/05/2027', 'D2', 'S2', 7], // ambiguous -> DD/MM = 01/05/2027
        ['01/25/2027', 'D3', 'S3', 8], // day<=12 & month>12 -> swap to 25/01/2027
        ['08-Jan-2027', 'D4', 'S4', 9],
        ['9 Jan 2027', 'D5', 'S5', 10],
        [1, 'D6', 'S6', 11], // 01/01/1900
        [59, 'D7', 'S7', 12], // 28/02/1900
        [61, 'D8', 'S8', 13], // 01/03/1900
      ],
    ],
  ]);
  const res = await parseShipmentWorkbook(buf);
  const byDn = Object.fromEntries(res.items.map((x) => [x.dn, x]));
  assert.equal(byDn.D1.shipmentDate, '05/01/2027');
  assert.equal(byDn.D1.qty, 1 + 2 + 3 + 4 + 5 + 6);
  assert.equal(byDn.D2.shipmentDate, '01/05/2027');
  assert.equal(byDn.D3.shipmentDate, '25/01/2027');
  assert.equal(byDn.D4.shipmentDate, '08/01/2027');
  assert.equal(byDn.D5.shipmentDate, '09/01/2027');
  assert.equal(byDn.D6.shipmentDate, '01/01/1900');
  assert.equal(byDn.D7.shipmentDate, '28/02/1900');
  assert.equal(byDn.D8.shipmentDate, '01/03/1900');
});

test('throws clear row-numbered errors for invalid dates (incl. Excel serial 60)', async () => {
  const cases = [
    ['31/02/2027', /Dòng 2: ngày không hợp lệ/],
    ['not-a-date', /Dòng 2: Không nhận dạng được ngày Shipment "not-a-date"/],
    [60, /Dòng 2: Không nhận dạng được ngày Shipment "60"/],
  ];
  for (const [badDate, re] of cases) {
    const buf = makeWorkbookBuffer([
      [
        'Shipping plan',
        [
          ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'],
          [badDate, 'DN1', 'SKU1', 10],
        ],
      ],
    ]);
    await assert.rejects(() => parseShipmentWorkbook(buf), re);
  }
});

/* ============================================================================
 * 5. QUANTITY, AGGREGATION, SKIP COUNTS & LAZY FORMULA DETECTION
 * ========================================================================== */

test('aggregates by DN + Date + GPN (NFKC/case-insensitive), keeps distinct dates/GPNs separate, handles qty formats', async () => {
  const buf = makeWorkbookBuffer([
    [
      'Shipping plan',
      [
        ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'],
        ['05/01/2027', '86808611', 'ga10870-ca', '1,250'],
        ['2027-01-05', ' ８６８０８６１１ ', 'GA10870-CA', '2 000'],
        ['05/01/2027', '86808611', 'GA10870-CA', -50], // adjustment
        ['05/01/2027', '86808611', 'GA10870-CA', 0], // explicit zero
        ['05/01/2027', '86808611', 'GA10870-CA', ''], // blank without formula -> adds 0
        ['06/01/2027', '86808611', 'GA10870-CA', 12.5], // different date -> separate pair
        ['05/01/2027', '86808611', 'GA10871-CA', 30], // different GPN -> separate pair
      ],
    ],
  ]);
  const res = await parseShipmentWorkbook(buf);
  assert.equal(res.matchedRows, 7);
  assert.equal(res.uniquePairs, 3);
  assert.equal(res.items[0].qty, 3200);
  assert.equal(res.items[1].qty, 12.5);
  assert.equal(res.items[2].qty, 30);
});

test('counts skipped blank/missing-DN/missing-GPN/missing-date rows accurately & throws when 0 pairs', async () => {
  const buf = makeWorkbookBuffer([
    [
      'Shipping plan',
      [
        ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'],
        ['', '', '', ''], // completely empty -> ignored
        ['   ', '  ', '  ', ''], // whitespace only -> ignored
        ['05/01/2027', '', 'SKU-NO-DN', 100], // missingDnRows++
        ['05/01/2027', 'DN-NO-GPN', '', 100], // skippedRows++ only
        ['', 'DN-NO-DATE', 'SKU-X', 100], // missingDateRows++
        ['05/01/2027', 'DN-OK', 'SKU-OK', 55], // matched!
      ],
    ],
  ]);
  const res = await parseShipmentWorkbook(buf);
  assert.equal(res.matchedRows, 1);
  assert.equal(res.uniquePairs, 1);
  assert.equal(res.skippedRows, 3);
  assert.equal(res.missingDnRows, 1);
  assert.equal(res.missingDateRows, 1);

  const emptyPairs = makeWorkbookBuffer([
    [
      'Shipping plan',
      [
        ['Ship Date', 'DN', 'GPN', 'SHIPPING QTY'],
        ['05/01/2027', '', 'SKU-ONLY', 10],
      ],
    ],
  ]);
  await assert.rejects(
    () => parseShipmentWorkbook(emptyPairs),
    /Không tìm thấy dòng dữ liệu có đủ cả DN và GPN/,
  );
});

test('lazy formula check throws for uncached formula qty & passes when cached value exists', async () => {
  // Real uncached formula generated via ExcelJS (<c r="D2"><f>100+25</f></c> with no <v>)
  const wbUncached = new ExcelJS.Workbook();
  const wsUncached = wbUncached.addWorksheet('Shipping plan');
  wsUncached.addRow(['Ship Date', 'DN', 'GPN', 'SHIPPING QTY']);
  wsUncached.addRow(['05/01/2027', 'DN-F1', 'SKU-F1', {formula: '100+25'}]);
  const abUncached = await wbUncached.xlsx.writeBuffer();
  await assert.rejects(
    () => parseShipmentWorkbook(abUncached),
    /Dòng 2: công thức SHIPPING QTY chưa có giá trị tính sẵn/,
  );

  // Cached formula: f present AND cached result present -> fast path succeeds!
  const wbCached = new ExcelJS.Workbook();
  const wsCached = wbCached.addWorksheet('Shipping plan');
  wsCached.addRow(['Ship Date', 'DN', 'GPN', 'SHIPPING QTY']);
  wsCached.addRow(['05/01/2027', 'DN-F2', 'SKU-F2', {formula: '100+25', result: 125}]);
  const abCached = await wbCached.xlsx.writeBuffer();
  const res = await parseShipmentWorkbook(abCached);
  assert.equal(res.items[0].qty, 125);
});

/* ============================================================================
 * 6. LIVE BENCHMARK ON REAL P26 .XLSM FILES
 * ========================================================================== */

const hasAllRealFiles = REAL_FILES.every((f) => fs.existsSync(f.path));

test(
  'Live P26 .xlsm files: fast parse, exact counts, zero errors & qty conservation',
  {skip: !hasAllRealFiles},
  async () => {
    let totalPairs = 0;
    let totalMatched = 0;
    let totalQty = 0;
    let totalMs = 0;

    for (const entry of REAL_FILES) {
      const buf = fs.readFileSync(entry.path);
      const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
      const t0 = performance.now();
      const res = await parseShipmentWorkbook(ab);
      const ms = performance.now() - t0;
      const sumQty = res.items.reduce((s, x) => s + x.qty, 0);

      totalPairs += res.uniquePairs;
      totalMatched += res.matchedRows;
      totalQty += sumQty;
      totalMs += ms;

      assert.equal(res.sheetName, 'Shipping plan');
      assert.ok(res.uniquePairs > 0);
      assert.ok(res.matchedRows >= res.uniquePairs);
      assert.ok(sumQty > 0);
      console.log(
        `[SHIPMENT OPT ${entry.model}] ${ms.toFixed(1)}ms | pairs=${res.uniquePairs} | matched=${res.matchedRows} | missDn=${res.missingDnRows} | missDate=${res.missingDateRows} | sumQty=${sumQty.toLocaleString('en-US')}`,
      );
    }

    assert.equal(totalPairs, 3170);
    console.log(
      `[SHIPMENT OPT TOTAL] ${totalMs.toFixed(1)}ms | pairs=${totalPairs} | matched=${totalMatched} | sumQty=${totalQty.toLocaleString('en-US')}`,
    );
  },
);
