import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import { validateAndNormalizeA1Input } from '../src/services/orderPacking.js';

function createMockA1Sheet(initialRows, { colCount = 17 } = {}) {
  const rows = initialRows.map((r) => {
    const arr = new Array(colCount).fill('');
    for (let i = 0; i < r.length; i++) arr[i] = r[i];
    return arr;
  });
  // Simulate formulas in cols G(7) = Box/PL and H(8) = Q'ty/pallet
  const formulas = initialRows.map((_, rIdx) => {
    const arr = new Array(colCount).fill('');
    if (rIdx >= 2) {
      arr[6] = `=E${rIdx + 1}*F${rIdx + 1}`;
      arr[7] = `=G${rIdx + 1}*D${rIdx + 1}`;
    }
    return arr;
  });

  return {
    rows,
    formulas,
    getLastRow: () => rows.length,
    getLastColumn: () => colCount,
    deleteRow: (rowNum) => {
      rows.splice(rowNum - 1, 1);
      formulas.splice(rowNum - 1, 1);
    },
    getRange: (startRow, startCol, numRows = 1, numCols = 1) => ({
      getValue: () => rows[startRow - 1]?.[startCol - 1] ?? '',
      getValues: () =>
        Array.from({ length: numRows }, (_, r) =>
          Array.from({ length: numCols }, (_, c) => rows[startRow - 1 + r]?.[startCol - 1 + c] ?? ''),
        ),
      getFormulas: () =>
        Array.from({ length: numRows }, (_, r) =>
          Array.from({ length: numCols }, (_, c) => formulas[startRow - 1 + r]?.[startCol - 1 + c] ?? ''),
        ),
      setValue: (v) => {
        while (rows.length < startRow) {
          rows.push(new Array(colCount).fill(''));
          formulas.push(new Array(colCount).fill(''));
        }
        rows[startRow - 1][startCol - 1] = v;
      },
      setValues: (matrix) => {
        for (let r = 0; r < numRows; r++) {
          while (rows.length < startRow + r) {
            rows.push(new Array(colCount).fill(''));
            formulas.push(new Array(colCount).fill(''));
          }
          for (let c = 0; c < numCols; c++) {
            rows[startRow - 1 + r][startCol - 1 + c] = matrix[r][c];
          }
        }
      },
      copyTo: (destRange) => {
        const srcFormula = formulas[startRow - 1]?.[startCol - 1] || '';
        const t = destRange._meta;
        for (let r = 0; r < t.numRows; r++) {
          formulas[t.startRow - 1 + r][t.startCol - 1] = srcFormula;
        }
      },
      _meta: { startRow, startCol, numRows, numCols },
    }),
  };
}

function loadGsA1Helpers() {
  const gsCode = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');
  return new Function(
    'SpreadsheetApp',
    `${gsCode};
    return {
      getA1Layout,
      findA1RowBySku,
      renumberA1TT,
      sanitizeA1Payload,
      upsertA1RowOnSheet,
      deleteA1RowOnSheet,
    };`,
  )({ CopyPasteType: { PASTE_FORMULA: 'PASTE_FORMULA' } });
}

const gs = loadGsA1Helpers();

function makeA1Fixture() {
  return createMockA1Sheet([
    ['MASTER A1'],
    ['TT', 'Model', 'SKU', 'CT', 'Box/layer', 'Layer/pallet', 'Box/PL', 'Q\'ty/pallet', 'Box size', '', 'Pallet size', 'Thùng trống'],
    [1, 'CGY4', 'SKU-FIRST', 10, 16, 6, 96, 960, '300x200', '', 'Pallet gỗ 1200x1000', '162*171*183.5'],
    [2, 'CGY4', 'SKU-MID',   30, 9,  4, 36, 1080, '-',      '', 'Pallet gỗ 1200x1000', '144*90.5*183.5'],
    [3, 'CGY4', 'SKU-LAST',  10, 19, 6, 114, 1140, '-',     '', 'Pallet gỗ 1200x1000', '162*171*183.5'],
  ]);
}

// ================= 1. Frontend validator tests =================
test('Valid A1 input trims NBSP/tabs/newlines, uppercases SKU/Model, strips commas/spaces & computes metrics', () => {
  const res = validateAndNormalizeA1Input(
    {
      model: '  \u00A0cgy4\t ',
      sku: '  ga11760-ca-jp  ',
      ct: ' 1,0 ',
      boxPerLayer: ' 1 9 ',
      layerPerPallet: ' 6 ',
      palletSize: '  Pallet   gỗ 1200x1000  ',
      boxSize: '  300x200x150 ',
      emptyBoxDim: '  162*171*183.5  ',
    },
    { existingSkuSet: new Set(['SKU-FIRST']) },
  );
  assert.equal(res.ok, true);
  assert.equal(res.value.model, 'CGY4');
  assert.equal(res.value.sku, 'GA11760-CA-JP');
  assert.equal(res.value.ct, 10);
  assert.equal(res.value.boxPerLayer, 19);
  assert.equal(res.value.layerPerPallet, 6);
  assert.equal(res.boxPerPl, 114);
  assert.equal(res.qtyPerPallet, 1140);
  assert.equal(res.value.palletSize, 'Pallet gỗ 1200x1000');
  assert.equal(res.value.boxSize, '300x200x150');
  assert.equal(res.value.emptyBoxDim, '162*171*183.5');
});

test('A1 validator rejects blank SKU, internal spaces, symbols-only, formula injection, >80 chars', () => {
  for (const bad of ['', '   ', 'SKU 1', '---', '=SUM(A1)', '+A', '-B', '@C', 'A'.repeat(81)]) {
    const res = validateAndNormalizeA1Input({
      sku: bad,
      ct: '10',
      boxPerLayer: '9',
      layerPerPallet: '4',
    });
    assert.equal(res.ok, false, `Expected error for SKU "${bad}"`);
    assert.ok(res.errors.sku);
  }
});

test('A1 validator enforces SKU uniqueness on create and rename, allows keeping own SKU on update', () => {
  const existing = new Set(['SKU-FIRST', 'SKU-MID']);
  // Create duplicate
  assert.ok(
    validateAndNormalizeA1Input(
      { sku: 'sku-first', ct: '10', boxPerLayer: '9', layerPerPallet: '4' },
      { existingSkuSet: existing },
    ).errors.sku,
  );
  // Update keeping same SKU (case-insensitive) -> OK
  assert.equal(
    validateAndNormalizeA1Input(
      { id: 'a1_1', sku: 'sku-first', ct: '12', boxPerLayer: '9', layerPerPallet: '4' },
      { existingSkuSet: existing, currentSku: 'SKU-FIRST' },
    ).ok,
    true,
  );
  // Update renaming to another existing SKU -> FAIL
  assert.ok(
    validateAndNormalizeA1Input(
      { id: 'a1_1', sku: 'SKU-MID', ct: '12', boxPerLayer: '9', layerPerPallet: '4' },
      { existingSkuSet: existing, currentSku: 'SKU-FIRST' },
    ).errors.sku,
  );
});

test('A1 validator rejects invalid CT / Box/layer / Layer/pallet and overflow product', () => {
  for (const bad of ['', '0', '-5', '10.5', 'abc', 'NaN', 'Infinity']) {
    assert.ok(validateAndNormalizeA1Input({ sku: 'S1', ct: bad, boxPerLayer: '9', layerPerPallet: '4' }).errors.ct);
    assert.ok(validateAndNormalizeA1Input({ sku: 'S1', ct: '10', boxPerLayer: bad, layerPerPallet: '4' }).errors.boxPerLayer);
    assert.ok(validateAndNormalizeA1Input({ sku: 'S1', ct: '10', boxPerLayer: '9', layerPerPallet: bad }).errors.layerPerPallet);
  }
  // Product > 10,000,000
  const overflow = validateAndNormalizeA1Input({
    sku: 'S1',
    ct: '10000',
    boxPerLayer: '1000',
    layerPerPallet: '10',
  });
  assert.equal(overflow.ok, false);
  assert.ok(overflow.errors.layerPerPallet);
});

test('A1 validator rejects formula injection and >120 chars on dimensions/model', () => {
  assert.ok(validateAndNormalizeA1Input({ sku: 'S1', model: '=BAD', ct: '1', boxPerLayer: '1', layerPerPallet: '1' }).errors.model);
  assert.ok(validateAndNormalizeA1Input({ sku: 'S1', model: 'M'.repeat(41), ct: '1', boxPerLayer: '1', layerPerPallet: '1' }).errors.model);
  assert.ok(validateAndNormalizeA1Input({ sku: 'S1', ct: '1', boxPerLayer: '1', layerPerPallet: '1', palletSize: '=BAD' }).errors.palletSize);
  assert.ok(validateAndNormalizeA1Input({ sku: 'S1', ct: '1', boxPerLayer: '1', layerPerPallet: '1', boxSize: 'B'.repeat(121) }).errors.boxSize);
  assert.ok(validateAndNormalizeA1Input({ sku: 'S1', ct: '1', boxPerLayer: '1', layerPerPallet: '1', emptyBoxDim: '+1' }).errors.emptyBoxDim);
});

// ================= 2. Apps Script A1 CRUD tests =================
test('GS upsertA1RowOnSheet CREATE appends at exact last row, copies formulas, renumbers TT, rejects duplicate', () => {
  const sheet = makeA1Fixture();
  const res = gs.upsertA1RowOnSheet(sheet, 'create', {}, {
    model: 'cgy4',
    sku: '  sku-new-jp ',
    ct: 15,
    boxPerLayer: 10,
    layerPerPallet: 5,
    boxSize: '200x100',
    palletSize: 'Pallet nhựa 1100*1100',
    emptyBoxDim: '111*222',
  });
  assert.equal(res.ok, true);
  assert.equal(res.rowNumber, 6);
  assert.equal(sheet.getLastRow(), 6);
  assert.equal(sheet.rows[5][0], 4);             // TT auto-numbered
  assert.equal(sheet.rows[5][2], 'SKU-NEW-JP');
  assert.equal(sheet.rows[5][3], 15);
  assert.equal(sheet.rows[5][10], 'Pallet nhựa 1100*1100');
  // Formulas copied to computed columns G(7) and H(8)!
  assert.ok(sheet.formulas[5][6]);
  assert.ok(sheet.formulas[5][7]);

  // Hard-coded sheet A1 (no formulas in template row) -> still auto-fills Box/PL and Q'ty/pallet numbers!
  sheet.formulas.forEach((row) => row.fill(''));
  const hardRes = gs.upsertA1RowOnSheet(sheet, 'create', {}, {
    model: 'CGY4',
    sku: 'GA12131-GBA',
    ct: 10,
    boxPerLayer: 24,
    layerPerPallet: 4,
    palletSize: 'Pallet gỗ 1200x1000',
  });
  assert.equal(hardRes.ok, true);
  assert.equal(sheet.rows[hardRes.rowNumber - 1][6], 96);  // 24 * 4
  assert.equal(sheet.rows[hardRes.rowNumber - 1][7], 960); // 96 * 10

  // Duplicate create rejected
  const dup = gs.upsertA1RowOnSheet(sheet, 'create', {}, {
    model: 'CGY4',
    sku: 'sku-new-jp',
    ct: 15,
    boxPerLayer: 10,
    layerPerPallet: 5,
  });
  assert.equal(dup.ok, false);
  assert.ok(dup.error.startsWith('SKU_EXISTS'));
});

test('GS upsertA1RowOnSheet UPDATE works in MIDDLE, after row shift, allows rename, rejects collision & keeps formulas', () => {
  const sheet = makeA1Fixture();
  // Hint row shifted (says 5 but SKU-MID is actually at row 4)
  const upd = gs.upsertA1RowOnSheet(sheet, 'update', { sku: 'sku-mid', rowNumber: 5 }, {
    model: 'CGY4',
    sku: 'SKU-MID-V2',
    ct: 20,
    boxPerLayer: 10,
    layerPerPallet: 6,
    palletSize: 'New Size',
  });
  assert.equal(upd.ok, true);
  assert.equal(upd.rowNumber, 4);
  assert.equal(sheet.rows[3][2], 'SKU-MID-V2');
  assert.equal(sheet.rows[3][3], 20);
  // Existing formulas in G & H untouched!
  assert.equal(sheet.formulas[3][6], '=E4*F4');
  assert.equal(sheet.formulas[3][7], '=G4*D4');

  // Renaming SKU-MID-V2 to SKU-FIRST must fail (SKU_EXISTS)
  const collide = gs.upsertA1RowOnSheet(sheet, 'update', { sku: 'SKU-MID-V2' }, {
    model: 'CGY4',
    sku: 'SKU-FIRST',
    ct: 20,
    boxPerLayer: 10,
    layerPerPallet: 6,
  });
  assert.equal(collide.ok, false);
  assert.ok(collide.error.startsWith('SKU_EXISTS'));

  // Missing SKU fails safely
  const missing = gs.upsertA1RowOnSheet(sheet, 'update', { sku: 'NON-EXISTENT' }, {
    model: 'CGY4',
    sku: 'ANY',
    ct: 10,
    boxPerLayer: 10,
    layerPerPallet: 6,
  });
  assert.equal(missing.ok, false);
  assert.equal(missing.error, 'SKU_NOT_FOUND');
});

test('GS deleteA1RowOnSheet deletes FIRST / MIDDLE / LAST cleanly, renumbers TT, handles missing SKU', () => {
  const sheet = makeA1Fixture();
  // Delete MIDDLE (SKU-MID at row 4)
  const d1 = gs.deleteA1RowOnSheet(sheet, { sku: 'sku-mid', rowNumber: 4 });
  assert.equal(d1.ok, true);
  assert.equal(d1.deletedRowNumber, 4);
  assert.equal(sheet.getLastRow(), 4);
  assert.equal(sheet.rows[2][0], 1);
  assert.equal(sheet.rows[2][2], 'SKU-FIRST');
  assert.equal(sheet.rows[3][0], 2);           // TT renumbered cleanly!
  assert.equal(sheet.rows[3][2], 'SKU-LAST');  // pulled up

  // Delete non-existent
  const dMissing = gs.deleteA1RowOnSheet(sheet, { sku: 'GHOST' });
  assert.equal(dMissing.ok, false);
  assert.equal(dMissing.error, 'SKU_NOT_FOUND');

  // Delete FIRST
  const dFirst = gs.deleteA1RowOnSheet(sheet, { sku: 'SKU-FIRST' });
  assert.equal(dFirst.ok, true);
  assert.equal(sheet.getLastRow(), 3);
  assert.equal(sheet.rows[2][0], 1);
  assert.equal(sheet.rows[2][2], 'SKU-LAST');
});

test('GS sanitizeA1Payload rejects invalid server-side inputs (defense in depth)', () => {
  assert.equal(gs.sanitizeA1Payload({ sku: '=HACK', ct: 10, boxPerLayer: 1, layerPerPallet: 1 }).ok, false);
  assert.equal(gs.sanitizeA1Payload({ sku: 'OK', ct: 0, boxPerLayer: 1, layerPerPallet: 1 }).ok, false);
  assert.equal(gs.sanitizeA1Payload({ sku: 'OK', ct: 10, boxPerLayer: -2, layerPerPallet: 1 }).ok, false);
  assert.equal(gs.sanitizeA1Payload({ sku: 'OK', ct: 10, boxPerLayer: 1, layerPerPallet: 1.5 }).ok, false);
  assert.equal(gs.sanitizeA1Payload({ sku: 'OK', ct: 10, boxPerLayer: 1, layerPerPallet: 1, palletSize: '@BAD' }).ok, false);
});

test('OrderPacking.gs enforces verifyAdminJwt on BOTH upsertA1Row and deleteA1Row', () => {
  const gsCode = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');
  assert.match(gsCode, /if \(action === 'upsertA1Row'\) \{\s*const adminAuth = verifyAdminJwt\(body\.authToken\);/);
  assert.match(gsCode, /if \(action === 'deleteA1Row'\) \{\s*const adminAuth = verifyAdminJwt\(body\.authToken\);/);
});
