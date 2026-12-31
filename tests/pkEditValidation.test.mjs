import assert from 'node:assert/strict';
import test from 'node:test';
import {
  buildA1Map,
  computeCheckSheetBoxMetrics,
  computePlanShipRow,
  generateCheckSheetRows,
  PK_PALLET_QTY_MAX,
  PK_REMARK_MAX_LEN,
  validateAndNormalizePkEdit,
} from '../src/services/orderPacking.js';

const baseCtx = {
  qtyPerFullPL: 1140,
  originalPalletQty: 260,
  planRemark: 'SW-01',
};

test('PK remark max length is 50 characters', () => {
  assert.equal(PK_REMARK_MAX_LEN, 50);
});

test('Valid edit trims NBSP, tabs, newlines and strips comma/space in SL Pallet (O)', () => {
  const res = validateAndNormalizePkEdit(
    { remark: '  \u00A0Lot\t12   OK \r\n ', palletQty: ' 1,140 ' },
    baseCtx,
  );
  assert.equal(res.ok, true);
  assert.equal(res.value.remark, 'Lot 12 OK');
  assert.equal(res.value.palletQty, 1140);
  assert.equal(res.isSameAsOriginal, false);
  assert.equal(Object.keys(res.errors).length, 0);
});

test('Empty remark is allowed (clearing note)', () => {
  const res = validateAndNormalizePkEdit({ remark: '   \u00A0 ', palletQty: '260' }, baseCtx);
  assert.equal(res.ok, true);
  assert.equal(res.value.remark, '');
  assert.equal(res.value.palletQty, 260);
});

test('Remark with exactly 50 characters passes; 51 characters fails', () => {
  const r50 = validateAndNormalizePkEdit({ remark: 'A'.repeat(50), palletQty: '260' }, baseCtx);
  assert.equal(r50.ok, true);
  assert.equal(r50.value.remark.length, 50);

  const r51 = validateAndNormalizePkEdit({ remark: 'A'.repeat(51), palletQty: '260' }, baseCtx);
  assert.equal(r51.ok, false);
  assert.ok(r51.errors.remark);
});

test('Remark Vietnamese Unicode characters at length 50 passes and trims correctly', () => {
  const text = `  ${'Đ'.repeat(25)}${'ủ'.repeat(25)}  `;
  const res = validateAndNormalizePkEdit({ remark: text, palletQty: '260' }, baseCtx);
  assert.equal(res.ok, true);
  assert.equal(res.value.remark.length, 50);
});

test('Remark formula injection (=, +, -, @) fails', () => {
  for (const bad of ['=SUM(A1)', '+1+1', '-CMD', '@evil']) {
    const res = validateAndNormalizePkEdit({ remark: bad, palletQty: '260' }, baseCtx);
    assert.equal(res.ok, false, `Expected remark error for "${bad}"`);
    assert.ok(res.errors.remark);
  }
});

test('SL Pallet (O) rejects empty, whitespace, 0, negative, decimal, text, NaN, Infinity', () => {
  for (const bad of ['', '   ', '0', '-10', '260.5', '12abc', 'NaN', 'Infinity']) {
    const res = validateAndNormalizePkEdit({ remark: 'OK', palletQty: bad }, baseCtx);
    assert.equal(res.ok, false, `Expected palletQty error for "${bad}"`);
    assert.ok(res.errors.palletQty);
  }
});

test('SL Pallet (O) rejects value exceeding Full Pallet capacity', () => {
  const res = validateAndNormalizePkEdit({ remark: 'OK', palletQty: '1141' }, baseCtx);
  assert.equal(res.ok, false);
  assert.ok(res.errors.palletQty);
});

test('SL Pallet (O) accepts spaces as thousands separator (e.g. "1 140")', () => {
  const res = validateAndNormalizePkEdit({ remark: 'OK', palletQty: ' 1 140 ' }, baseCtx);
  assert.equal(res.ok, true);
  assert.equal(res.value.palletQty, 1140);
});

test('SL Pallet (O) rejects value above max limit when Master A1 is missing', () => {
  const res = validateAndNormalizePkEdit(
    { remark: 'OK', palletQty: String(PK_PALLET_QTY_MAX + 1) },
    { qtyPerFullPL: 0, originalPalletQty: 100, planRemark: '' },
  );
  assert.equal(res.ok, false);
  assert.ok(res.errors.palletQty);
});

test('SL Pallet (O) with missing Master A1 allows positive integer with warning', () => {
  const res = validateAndNormalizePkEdit(
    { remark: 'OK', palletQty: '500' },
    { qtyPerFullPL: 0, originalPalletQty: 500, planRemark: 'OK' },
  );
  assert.equal(res.ok, true);
  assert.ok(res.warnings.palletQty);
});

test('isSameAsOriginal is true when trimmed values match original Plan/split values', () => {
  const res = validateAndNormalizePkEdit(
    { remark: '  SW-01  ', palletQty: ' 260 ' },
    baseCtx,
  );
  assert.equal(res.ok, true);
  assert.equal(res.isSameAsOriginal, true);
});

test('generateCheckSheetRows recalculates LAYER and box metrics after override', () => {
  const a1Map = buildA1Map([
    {
      id: 'a1_1',
      model: 'CGY4',
      sku: 'GA12135-US',
      ct: 10,
      boxPerLayer: 19,
      layerPerPallet: 6,
      palletSize: '1200x1000',
    },
  ]);
  const plan = computePlanShipRow(
    {
      id: 'ps_1',
      shipDate: '2027-01-09',
      sku: 'GA12135-US',
      qty: 1400,
      dn: '86831716',
      remark: 'ORIG',
      country: 'US',
      forwarder: 'DGF',
      ncuCu: 'CU',
    },
    a1Map,
  );

  // Override pallet 1 (260 -> 1140 Full) and remark
  const rows = generateCheckSheetRows([plan], a1Map, {
    'dn:86831716#1': { manualRemark: 'EDITED', palletQtyOverride: '1140' },
  });
  assert.equal(rows.length, 2);
  assert.equal(rows[0].palletQty, 1140);
  assert.equal(rows[0].isFullPallet, true);
  assert.equal(rows[0].layer, '-');
  assert.equal(rows[0].remark, 'EDITED');
  assert.equal(rows[0].hasManualRemark, true);
  assert.equal(rows[0].isQtyOverridden, true);
  assert.equal(rows[0].isRowOverridden, true);
  assert.equal(rows[0].filledBoxes, 114);
  assert.equal(rows[0].emptyBoxes, 0);
  assert.equal(rows[0].totalBoxes, 114);

  // Only remark edited -> still marks isRowOverridden = true
  const remarkOnly = generateCheckSheetRows([plan], a1Map, {
    'dn:86831716#1': { manualRemark: 'NOTE' },
  });
  assert.equal(remarkOnly[0].isQtyOverridden, false);
  assert.equal(remarkOnly[0].hasManualRemark, true);
  assert.equal(remarkOnly[0].isRowOverridden, true);
});

test('DHL Express always produces 0 emptyBoxes', () => {
  const m = computeCheckSheetBoxMetrics(260, 10, 19, 'DHL Express');
  assert.equal(m.filledBoxes, 26);
  assert.equal(m.emptyBoxes, 0);
  assert.equal(m.totalBoxes, 26);
});
