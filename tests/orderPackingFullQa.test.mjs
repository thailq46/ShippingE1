import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import * as XLSX from 'xlsx';
import {
  buildA1Map,
  buildMultiPalletColorMap,
  buildSummaryMatrix,
  computePlanShipRow,
  generateCheckSheetRows,
  parseDcShipmentFile,
  splitQtyIntoPallets,
  validateAndNormalizePlanRowInput,
} from '../src/services/orderPacking.js';
import { buildPkCopyPayload } from '../src/utils/pkCopyHelpers.js';

const REAL_XLSM_PATH =
  'C:/Users/xinph/.gemini/antigravity/brain/fa77ae7f-50eb-4910-904d-ab0a3a0e02eb/.user_uploaded/media_1798793753765_ad85ccd4.xlsm';
const HAS_REAL_FILE = fs.existsSync(REAL_XLSM_PATH);

function readRealBuffer() {
  const buf = fs.readFileSync(REAL_XLSM_PATH);
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

test('splitQtyIntoPallets enforces non-full FIRST then full and exact sum invariant', () => {
  assert.deepEqual(splitQtyIntoPallets(1140, 1140), [{ qty: 1140, isFull: true, layer: '-' }]);
  assert.deepEqual(splitQtyIntoPallets(2280, 1140), [
    { qty: 1140, isFull: true, layer: '-' },
    { qty: 1140, isFull: true, layer: '-' },
  ]);
  assert.deepEqual(splitQtyIntoPallets(260, 1140), [
    { qty: 260, isFull: false, layer: 'Non Full Pallet' },
  ]);
  assert.deepEqual(splitQtyIntoPallets(1, 1140), [
    { qty: 1, isFull: false, layer: 'Non Full Pallet' },
  ]);
  // Remainder MUST come first (620), then 5 full pallets of 1140
  const split = splitQtyIntoPallets(6320, 1140);
  assert.deepEqual(
    split.map((p) => p.qty),
    [620, 1140, 1140, 1140, 1140, 1140],
  );
  assert.equal(split[0].isFull, false);
  assert.equal(split[0].layer, 'Non Full Pallet');
  assert.equal(split[1].isFull, true);
  assert.equal(split[1].layer, '-');
  assert.equal(split.reduce((a, b) => a + b.qty, 0), 6320);
  // Missing / zero capacity keeps qty intact as 1 pallet
  assert.deepEqual(splitQtyIntoPallets(500, 0), [
    { qty: 500, isFull: false, layer: 'Non Full Pallet' },
  ]);
  assert.deepEqual(splitQtyIntoPallets(0, 1140), []);
});

test('validateAndNormalizePlanRowInput accepts real CGY4 NCU/CU mix labels while rejecting junk/formulas', () => {
  assert.equal(
    validateAndNormalizePlanRowInput({
      shipDate: '2026-12-08',
      sku: 'GA10862-US',
      qty: '7980',
      dn: '86823484',
      country: 'US',
      forwarder: 'DGF',
      ncuCu: '7/12 CU+NCU, 7/19 CU',
    }).ok,
    true,
  );
  assert.equal(
    validateAndNormalizePlanRowInput({
      shipDate: '2026-12-08',
      sku: 'GA10862-US',
      qty: '2190',
      ncuCu: '7/5 NCU, 7/12 CU',
    }).ok,
    true,
  );
  assert.ok(
    validateAndNormalizePlanRowInput({
      shipDate: '2026-12-08',
      sku: 'GA10862-US',
      qty: '10',
      ncuCu: 'XYZ',
    }).errors.ncuCu,
  );
  assert.ok(
    validateAndNormalizePlanRowInput({
      shipDate: '2026-12-08',
      sku: 'GA10862-US',
      qty: '10',
      ncuCu: '=CU',
    }).errors.ncuCu,
  );
});

test('parseDcShipmentFile throws clear error when a required column (qty) is missing instead of returning 0 rows', () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ['Ship Date', 'GPN', 'MY_CUSTOM_QTY_COL', 'DN', 'SW'],
    ['2027-01-05', 'GA10869-CA', 1140, '86831707', 'CP4A.001'],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Shipping plan');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  assert.throws(
    () => parseDcShipmentFile(buf, 'MISSING_QTY.xlsx'),
    (err) => {
      assert.match(err.message, /Thiếu cột bắt buộc/);
      assert.match(err.message, /Q'ty|SHIPPING QTY/);
      return true;
    },
  );
});

test('parseDcShipmentFile auto-discovers renamed data sheet in multi-sheet workbook (not at index 0)', () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([['Overview'], ['Instructions']]),
    'Summary Tab',
  );
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['Title'],
      ['Ship Date', 'GPN', 'SHIPPING QTY', 'DN', 'SW', 'Destination country', 'Fowarder', 'CU/NCU'],
      ['2027-01-05', 'GA10869-CA', 1140, '86831707', 'CP4A.001', 'CA', 'DGF', 'CU'],
    ]),
    'Ke hoach xuat hang',
  );
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  const parsed = parseDcShipmentFile(buf, 'MULTI_RENAMED.xlsx');
  assert.equal(parsed.sheetName, 'Ke hoach xuat hang');
  assert.equal(parsed.rows.length, 1);
  assert.equal(parsed.rows[0].qty, 1140);
});

test('parseDcShipmentFile handles huge phantom !ref columns (e.g. XEW = 16,377 cols) cleanly', () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ['Ship Date', 'GPN', 'SHIPPING QTY', 'DN', 'SW', 'Destination country', 'Fowarder', 'CU/NCU'],
    ['2027-01-05', 'GA10869-CA', 1140, '86831707', 'CP4A.001', 'CA', 'DGF', 'CU'],
  ]);
  // Simulate Excel accidental formatting out to XEW column
  ws['!ref'] = 'A1:XEW50';
  XLSX.utils.book_append_sheet(wb, ws, 'Shipping plan');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  const t0 = performance.now();
  const parsed = parseDcShipmentFile(buf, 'PHANTOM_COLS.xlsx');
  const ms = performance.now() - t0;
  assert.equal(parsed.rows.length, 1);
  assert.equal(parsed.rows[0].qty, 1140);
  assert.ok(ms < 1000, `Expected fast parse with trimmed !ref, got ${ms.toFixed(1)}ms`);
});

test('parseDcShipmentFile supports full column rename, reverse column order, and CRLF multiline headers', () => {
  const wb = XLSX.utils.book_new();
  const headers = [
    'Ngày giao\r\nhàng',
    'Mã SP mới',
    'Số lượng\r\nxuất',
    'Số phiếu DN',
    'Ghi chú SW',
    'Quốc gia',
    'Đơn vị VC',
    'Loại tem',
  ];
  const row1 = ['2027-01-05', 'GA10869-CA', 1140, '86831707', 'CP4A.001', 'CA', 'DGF', 'CU'];
  const row2 = ['2027-01-06', 'GA12136-US', 620, '86831708', '', 'US', 'DSV', 'NCU'];

  // Reversed column order + renamed sheet + CRLF headers
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      [...headers].reverse(),
      [...row1].reverse(),
      [...row2].reverse(),
    ]),
    'Ke hoach',
  );
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  const parsed = parseDcShipmentFile(buf, 'RENAMED_REV.xlsx', {
    dcSource: {
      shipDate: 'Ngày giao hàng',
      sku: 'Mã SP mới',
      qty: 'Số lượng xuất',
      dn: 'Số phiếu DN',
      remark: 'Ghi chú SW',
      country: 'Quốc gia',
      forwarder: 'Đơn vị VC',
      ncuCu: 'Loại tem',
    },
  });
  assert.equal(parsed.sheetName, 'Ke hoach');
  assert.equal(parsed.rows.length, 2);
  assert.equal(parsed.rows[0].sku, 'GA10869-CA');
  assert.equal(parsed.rows[0].qty, 1140);
  assert.equal(parsed.rows[1].sku, 'GA12136-US');
  assert.equal(parsed.rows[1].qty, 620);
});

test('parseDcShipmentFile does NOT falsely match decoy columns (GPS qty, SKU Type, PO date)', () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ['PO date', 'SKU Type', 'GPS qty', 'DN CHECK', 'SW_BACKUP', 'Carrier'],
    ['2027-01-05', 'STD', 999, 'OK', 'X', 'DHL'],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Shipping plan');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  assert.throws(() => parseDcShipmentFile(buf, 'DECOYS.xlsx'), /Không nhận diện được/);
});

test(
  'REAL FILE QA: CGY4_Shipments_20270105-07-08-09.xlsm parses fast and passes all invariants',
  { skip: !HAS_REAL_FILE },
  () => {
    const ab = readRealBuffer();
    const t0 = performance.now();
    const parsed = parseDcShipmentFile(ab, 'CGY4_Shipments_20270105-07-08-09.xlsm');
    const elapsedMs = performance.now() - t0;

    // Must be massively faster than previous 13,509ms!
    assert.ok(elapsedMs < 3500, `Expected real .xlsm parse < 3500ms, got ${elapsedMs.toFixed(1)}ms`);
    assert.equal(parsed.sheetName, 'Shipping plan');
    assert.equal(parsed.headerRow, 6);
    assert.equal(parsed.rows.length, 1388);
    assert.deepEqual(parsed.mappedColumns, {
      shipDate: 'B',
      sku: 'C',
      qty: 'Y',
      dn: 'X',
      remark: 'E',
      country: 'L',
      forwarder: 'M',
      ncuCu: 'H',
    });

    const uniqueSkus = [...new Set(parsed.rows.map((r) => r.sku))];
    const a1Rows = [];
    uniqueSkus.forEach((sku, idx) => {
      a1Rows.push({
        id: `a1_${idx}`,
        tt: idx + 1,
        model: 'CGY4',
        sku,
        ct: 10,
        boxPerLayer: 38,
        layerPerPallet: 3,
        palletSize: 'Pallet gỗ 1200x1000',
      });
      a1Rows.push({
        id: `a1_jp_${idx}`,
        tt: idx + 1000,
        model: 'CGY4',
        sku: `${sku}-JP`,
        ct: 10,
        boxPerLayer: 30,
        layerPerPallet: 4,
        palletSize: 'Pallet JP',
      });
    });
    const a1Map = buildA1Map(a1Rows);

    const planComputed = parsed.rows.map((r) => computePlanShipRow(r, a1Map));
    const totalPlanQty = planComputed.reduce((s, r) => s + r.qty, 0);
    assert.equal(totalPlanQty, 1256854);

    // JP country with -CA SKU MUST resolve to -JP spec!
    const jpSample = planComputed.find((r) => r.country === 'JP');
    assert.ok(jpSample);
    assert.equal(jpSample.keySku, `${jpSample.sku}-JP`);
    assert.equal(jpSample.palletSize, 'Pallet JP');
    assert.equal(jpSample.qtyPerFullPL, 1200);

    // Check sheet PK split invariant + DHL emptyBoxes === 0 + Non-Full before Full
    const pkRows = generateCheckSheetRows(planComputed, a1Map, {});
    const totalPkQty = pkRows.reduce((s, r) => s + r.palletQty, 0);
    assert.equal(totalPkQty, totalPlanQty);

    const dhlViolations = pkRows.filter(
      (r) => /dhl\s*express/i.test(r.forwarder) && r.emptyBoxes !== 0,
    );
    assert.equal(dhlViolations.length, 0);

    const byPlanId = new Map();
    for (const p of pkRows) {
      if (!byPlanId.has(p.planRowId)) byPlanId.set(p.planRowId, []);
      byPlanId.get(p.planRowId).push(p);
    }
    for (const [, grp] of byPlanId) {
      let seenFull = false;
      for (const p of grp) {
        if (p.isFullPallet) seenFull = true;
        else assert.equal(seenFull, false, 'Non Full Pallet must precede Full Pallet');
      }
    }

    // Sheet4 summary matrix invariant
    const matrix = buildSummaryMatrix(pkRows);
    assert.equal(matrix.grandTotal, totalPlanQty);

    // Color map + Copy HTML payload sanity
    const colorMap = buildMultiPalletColorMap(pkRows, { startIndex: 0 });
    assert.ok(colorMap.size > 0);
    const copyPayload = buildPkCopyPayload(pkRows.slice(0, 30), colorMap);
    assert.equal(copyPayload.rowCount, 30);
    assert.equal(copyPayload.colCount, 14);
  },
);
