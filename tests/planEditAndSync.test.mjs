import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import {
  buildA1Map,
  buildPlanEditChangeParts,
  computePlanShipRow,
  generateCheckSheetRows,
  mergeRemarkForEdit,
} from '../src/services/orderPacking.js';

// ================= Mock Google Sheet (supports insertRowsAfter, deleteRow, formulas, backgrounds) =================
function createMockSheet(initialRows, { colCount = 18 } = {}) {
  const rows = initialRows.map((r) => {
    const arr = new Array(colCount).fill('');
    for (let i = 0; i < r.length; i++) arr[i] = r[i];
    return arr;
  });
  const formulas = initialRows.map((r, rIdx) => {
    const arr = new Array(colCount).fill('');
    if (rIdx >= 1) {
      // Simulate formula in col G (7) and col P (16)
      arr[6] = `=VLOOKUP(H${rIdx + 1},Plan!A:V,2,0)`;
      arr[15] = `=ROUNDUP(O${rIdx + 1}/10,0)`;
    }
    return arr;
  });
  const bgs = initialRows.map(() => new Array(colCount).fill(null));

  const sheet = {
    rows,
    formulas,
    bgs,
    getLastRow: () => rows.length,
    getLastColumn: () => colCount,
    insertRowsAfter: (afterRow, howMany) => {
      for (let i = 0; i < howMany; i++) {
        rows.splice(afterRow, 0, new Array(colCount).fill(''));
        formulas.splice(afterRow, 0, new Array(colCount).fill(''));
        bgs.splice(afterRow, 0, new Array(colCount).fill(null));
      }
    },
    deleteRow: (rowNum) => {
      rows.splice(rowNum - 1, 1);
      formulas.splice(rowNum - 1, 1);
      bgs.splice(rowNum - 1, 1);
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
        if (!rows[startRow - 1]) rows[startRow - 1] = new Array(colCount).fill('');
        rows[startRow - 1][startCol - 1] = v;
      },
      setValues: (matrix) => {
        for (let r = 0; r < numRows; r++) {
          while (rows.length < startRow + r) {
            rows.push(new Array(colCount).fill(''));
            formulas.push(new Array(colCount).fill(''));
            bgs.push(new Array(colCount).fill(null));
          }
          for (let c = 0; c < numCols; c++) {
            rows[startRow - 1 + r][startCol - 1 + c] = matrix[r][c];
          }
        }
      },
      getBackground: () => bgs[startRow - 1]?.[startCol - 1] ?? null,
      setBackground: (color) => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            if (bgs[startRow - 1 + r]) bgs[startRow - 1 + r][startCol - 1 + c] = color;
          }
        }
      },
      setBackgrounds: (matrix) => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            if (bgs[startRow - 1 + r]) bgs[startRow - 1 + r][startCol - 1 + c] = matrix[r][c];
          }
        }
      },
      setNumberFormat: () => {},
      copyTo: (destRange) => {
        const srcFormula = formulas[startRow - 1]?.[startCol - 1] || '';
        const target = destRange._meta;
        for (let r = 0; r < target.numRows; r++) {
          formulas[target.startRow - 1 + r][target.startCol - 1] = srcFormula;
        }
      },
      _meta: { startRow, startCol, numRows, numCols },
    }),
  };
  return sheet;
}

function loadOrderPackingGsHelpers() {
  const gsCode = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');
  const mockSpreadsheetApp = { CopyPasteType: { PASTE_FORMULA: 'PASTE_FORMULA' } };
  const api = new Function(
    'SpreadsheetApp',
    `${gsCode};
    return {
      buildEditChangePartsGs,
      mergeRemarkForEditGs,
      findPlanRowForUpdate,
      findPkRowIndicesForTarget,
      syncPkRowsInPlace,
    };`,
  )(mockSpreadsheetApp);
  return api;
}

const gs = loadOrderPackingGsHelpers();

// ================= 1. Remark preservation & merge tests =================
test('Remark empty -> writes edit note cleanly without leading separator', () => {
  const parts = buildPlanEditChangeParts({ qty: 260 }, { qty: 960 });
  assert.deepEqual(parts, ['SL: 260→960']);
  assert.equal(mergeRemarkForEdit('', '', parts), '[Sửa SL: 260→960]');
  assert.equal(gs.mergeRemarkForEditGs('', '', parts), '[Sửa SL: 260→960]');
});

test('Remark with existing SW/Batch code (CP4A.261205.008.B2) appends edit note and preserves original', () => {
  const orig = 'CP4A.261205.008.B2';
  const parts = buildPlanEditChangeParts({ qty: 260 }, { qty: 960 });
  const expected = 'CP4A.261205.008.B2 | [Sửa SL: 260→960]';
  assert.equal(mergeRemarkForEdit(orig, orig, parts), expected);
  assert.equal(gs.mergeRemarkForEditGs(orig, orig, parts), expected);
});

test('Remark preserved even if user accidentally clears remark field while editing qty', () => {
  const orig = 'CD1A.260905.001.A1';
  const parts = buildPlanEditChangeParts({ qty: 100 }, { qty: 300 });
  const expected = 'CD1A.260905.001.A1 | [Sửa SL: 100→300]';
  assert.equal(mergeRemarkForEdit(orig, '   ', parts), expected);
  assert.equal(gs.mergeRemarkForEditGs(orig, '   ', parts), expected);
});

test('Remark preserved when user types new note overwriting original', () => {
  const orig = 'CP4A.261205.008.B2';
  const parts = buildPlanEditChangeParts({ qty: 260 }, { qty: 500 });
  const expected = 'CP4A.261205.008.B2 | Hàng gấp | [Sửa SL: 260→500]';
  assert.equal(mergeRemarkForEdit(orig, 'Hàng gấp', parts), expected);
  assert.equal(gs.mergeRemarkForEditGs(orig, 'Hàng gấp', parts), expected);
});

test('Remark user keeps original prefix and adds suffix -> no duplication', () => {
  const orig = 'CP4A.261205.008.B2';
  const res = mergeRemarkForEdit(orig, 'CP4A.261205.008.B2 | OK', ['SL: 260→500']);
  assert.equal(res, 'CP4A.261205.008.B2 | OK | [Sửa SL: 260→500]');
  assert.equal(gs.mergeRemarkForEditGs(orig, 'CP4A.261205.008.B2 | OK', ['SL: 260→500']), res);
});

test('Remark multiple consecutive edits keep full history without duplicating SW code', () => {
  const r1 = mergeRemarkForEdit('CP4A.261205.008.B2', 'CP4A.261205.008.B2', ['SL: 260→500']);
  const r2 = mergeRemarkForEdit(r1, r1, ['SL: 500→960']);
  assert.equal(r2, 'CP4A.261205.008.B2 | [Sửa SL: 260→500] | [Sửa SL: 500→960]');
  assert.equal(gs.mergeRemarkForEditGs(r1, r1, ['SL: 500→960']), r2);
});

test('Remark multiple fields changed in one save combine cleanly', () => {
  const parts = buildPlanEditChangeParts(
    { qty: 260, shipDate: '2027-01-09', forwarder: 'DSV', country: 'NL', ncuCu: 'CU' },
    { qty: 960, shipDate: '2027-01-10', forwarder: 'DGF', country: 'US', ncuCu: 'NCU' },
  );
  const res = mergeRemarkForEdit('CP4A.261205.008.B2', 'CP4A.261205.008.B2', parts);
  assert.equal(res, 'CP4A.261205.008.B2 | [Sửa SL: 260→960; Ngày: 09/01→10/01; CT: NL→US; FWD: DSV→DGF; Loại: CU→NCU]');
});

test('Remark long history stays <= 500 chars while preserving SW code & latest edit note', () => {
  const orig = 'CP4A.261205.008.B2';
  const huge = `${orig} | ${'X'.repeat(490)}`;
  const res = mergeRemarkForEdit(huge, huge, ['SL: 260→960'], 500);
  assert.ok(res.length <= 500);
  assert.ok(res.startsWith('CP4A.261205.008.B2'));
  assert.ok(res.endsWith('[Sửa SL: 260→960]'));
});

test('Remark trims NBSP and tabs before merging', () => {
  const res = mergeRemarkForEdit('  \u00A0CP4A.261205.008.B2\t ', '  \u00A0CP4A.261205.008.B2 ', ['SL: 10→20']);
  assert.equal(res, 'CP4A.261205.008.B2 | [Sửa SL: 10→20]');
});

test('Direct Remark edit without changing other fields writes EXACTLY what user entered/cleared', () => {
  const onlyNotes = '[Sửa SL: 6320→1140] | [Sửa SL: 1140→6320]';
  assert.equal(mergeRemarkForEdit(onlyNotes, '', []), '');
  assert.equal(gs.mergeRemarkForEditGs(onlyNotes, '', []), '');

  // Xóa sạch kể cả khi đang có mã SW/Batch -> cập nhật đúng rỗng ""
  const withCode = 'CP4A.261205.008.B2 | [Sửa SL: 260→960]';
  assert.equal(mergeRemarkForEdit(withCode, '', []), '');
  assert.equal(gs.mergeRemarkForEditGs(withCode, '', []), '');

  // Xóa bớt / chỉ còn dấu | hoặc khoảng trắng -> coi như rỗng ""
  assert.equal(mergeRemarkForEdit(withCode, '   |  ', []), '');
  assert.equal(gs.mergeRemarkForEditGs(withCode, '   |  ', []), '');

  // Gõ đè trực tiếp -> lưu đúng text mới
  assert.equal(mergeRemarkForEdit(withCode, 'Ghi chú mới', []), 'Ghi chú mới');
  assert.equal(gs.mergeRemarkForEditGs(withCode, 'Ghi chú mới', []), 'Ghi chú mới');
});

// ================= 2. Finding Plan row when shifted by other users =================
test('findPlanRowForUpdate locates row by hint OR after row shift OR disambiguates by date/qty', () => {
  const sheet = createMockSheet([
    ['H1'],
    ['H2'],
    ['', '', '', '2027-01-09', '', '', '', 'SKU-A', 100, '86800001'], // row 3
    ['', '', '', '2027-01-09', '', '', '', 'SKU-B', 200, '86800002'], // row 4
    ['', '', '', '2027-01-10', '', '', '', 'SKU-B', 300, '86800002'], // row 5 (duplicate SKU+DN!)
    ['', '', '', '2027-01-09', '', '', '', 'SKU-C', 400, '86800003'], // row 6
  ]);
  const cols = { shipDate: 4, sku: 8, qty: 9, dn: 10, remark: 11 };

  // Hint matches exactly
  assert.equal(gs.findPlanRowForUpdate(sheet, cols, 3, { sku: 'SKU-A', dn: '86800001', rowNumber: 3 }, 'UTC'), 3);
  // Hint shifted (e.g. someone inserted rows above) -> finds SKU-C at row 6!
  assert.equal(gs.findPlanRowForUpdate(sheet, cols, 3, { sku: 'SKU-C', dn: '86800003', rowNumber: 4 }, 'UTC'), 6);
  // Duplicate SKU+DN -> disambiguates using shipDate + qty
  assert.equal(
    gs.findPlanRowForUpdate(sheet, cols, 3, { sku: 'SKU-B', dn: '86800002', shipDate: '2027-01-10', qty: 300, rowNumber: 99 }, 'UTC'),
    5,
  );
  // Missing row -> returns -1 (never updates wrong row!)
  assert.equal(gs.findPlanRowForUpdate(sheet, cols, 3, { sku: 'NOPE', dn: '99999999', rowNumber: 3 }, 'UTC'), -1);
});

// ================= 3. Finding PK rows (multi-SKU same DN & empty DN guard) =================
test('findPkRowIndicesForTarget filters by BOTH DN and SKU, and refuses empty DN', () => {
  const sheet = createMockSheet([
    ['H1'], ['H2'], ['H3'], ['H4'], ['H5'],
    ['', '', '', '', '', '', 'SKU-A', '86800010', '', '', '', '', '', '', 200], // row 6
    ['', '', '', '', '', '', 'SKU-B', '86800010', '', '', '', '', '', '', 300], // row 7 (same DN, diff SKU!)
    ['', '', '', '', '', '', 'SKU-A', '86800010', '', '', '', '', '', '', 960], // row 8 (non-adjacent!)
    ['', '', '', '', '', '', 'SKU-C', '', '', '', '', '', '', '', 50],          // row 9 (empty DN)
  ]);

  assert.deepEqual(gs.findPkRowIndicesForTarget(sheet, 8, 7, 6, '86800010', 'SKU-A'), [6, 8]);
  assert.deepEqual(gs.findPkRowIndicesForTarget(sheet, 8, 7, 6, '86800010', 'SKU-B'), [7]);
  assert.deepEqual(gs.findPkRowIndicesForTarget(sheet, 8, 7, 6, '', 'SKU-C'), []);
});

// ================= 4. In-place PK sync: FIRST / MIDDLE / LAST / NON-ADJACENT =================
function makePkSheetFixture() {
  return createMockSheet([
    ['H1'], ['H2'], ['H3'], ['H4'], ['H5'],
    ['', '', '', '', '', '', 'SKU-FIRST', '1001', '', '', '', '', '', '', 260],  // row 6 (FIRST)
    ['', '', '', '', '', '', 'SKU-MID',   '1002', '', '', '', '', '', '', 200],  // row 7 (MIDDLE)
    ['', '', '', '', '', '', 'SKU-MID',   '1002', '', '', '', '', '', '', 960],  // row 8 (MIDDLE)
    ['', '', '', '', '', '', 'SKU-OTHER', '1003', '', '', '', '', '', '', 410],  // row 9 (OTHER)
    ['', '', '', '', '', '', 'SKU-LAST',  '1004', '', '', '', '', '', '', 260],  // row 10 (LAST)
  ]);
}

test('PK sync CASE A (MIDDLE, same count 2 -> 2): replaces in-place without shifting neighbors', () => {
  const sheet = makePkSheetFixture();
  const res = gs.syncPkRowsInPlace(
    sheet,
    [7, 8],
    [{ dn: '1002', palletQty: 300 }, { dn: '1002', palletQty: 960 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'replace');
  assert.equal(res.inserted, 0);
  assert.equal(res.deleted, 0);
  assert.equal(sheet.getLastRow(), 10);
  assert.equal(sheet.rows[5][14], 260);  // FIRST untouched
  assert.equal(sheet.rows[6][14], 300);  // MID 1 updated
  assert.equal(sheet.rows[7][14], 960);  // MID 2 updated
  assert.equal(sheet.rows[8][14], 410);  // OTHER untouched
  assert.equal(sheet.rows[9][14], 260);  // LAST untouched
});

test('PK sync CASE B (MIDDLE, expand 1 -> 3): inserts rows AFTER target, pushes neighbors down & copies formulas', () => {
  const sheet = createMockSheet([
    ['H1'], ['H2'], ['H3'], ['H4'], ['H5'],
    ['', '', '', '', '', '', 'SKU-FIRST', '1001', '', '', '', '', '', '', 260],  // row 6
    ['', '', '', '', '', '', 'SKU-MID',   '1002', '', '', '', '', '', '', 200],  // row 7 (MIDDLE -> expands to 3 rows!)
    ['', '', '', '', '', '', 'SKU-OTHER', '1003', '', '', '', '', '', '', 410],  // row 8 -> must shift to row 10!
    ['', '', '', '', '', '', 'SKU-LAST',  '1004', '', '', '', '', '', '', 500],  // row 9 -> must shift to row 11!
  ]);
  const res = gs.syncPkRowsInPlace(
    sheet,
    [7],
    [{ dn: '1002', palletQty: 180 }, { dn: '1002', palletQty: 960 }, { dn: '1002', palletQty: 960 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'expand');
  assert.equal(res.inserted, 2);
  assert.deepEqual(res.finalIndices, [7, 8, 9]);
  assert.equal(sheet.getLastRow(), 11);
  // Check exact values & neighbors preserved!
  assert.equal(sheet.rows[5][7], '1001');
  assert.equal(sheet.rows[6][14], 180);
  assert.equal(sheet.rows[7][14], 960);
  assert.equal(sheet.rows[8][14], 960);
  assert.equal(sheet.rows[9][7], '1003');  // OTHER shifted cleanly to row 10!
  assert.equal(sheet.rows[9][14], 410);
  assert.equal(sheet.rows[10][7], '1004'); // LAST shifted cleanly to row 11!
  assert.equal(sheet.rows[10][14], 500);
  // Inserted rows got formulas copied!
  assert.ok(sheet.formulas[7][6]);
  assert.ok(sheet.formulas[8][15]);
  // All 3 rows share identical pastel group color!
  assert.ok(sheet.bgs[6][4]);
  assert.equal(sheet.bgs[6][4], sheet.bgs[7][4]);
  assert.equal(sheet.bgs[7][4], sheet.bgs[8][4]);
});

test('PK sync CASE B2 (FIRST, expand 1 -> 2): inserts right after row 6, shifts entire sheet down cleanly', () => {
  const sheet = makePkSheetFixture();
  const res = gs.syncPkRowsInPlace(
    sheet,
    [6],
    [{ dn: '1001', palletQty: 400 }, { dn: '1001', palletQty: 960 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'expand');
  assert.equal(res.inserted, 1);
  assert.equal(sheet.getLastRow(), 11);
  assert.equal(sheet.rows[5][14], 400);
  assert.equal(sheet.rows[6][14], 960);
  assert.equal(sheet.rows[7][7], '1002'); // shifted from row 7 -> row 8
  assert.equal(sheet.rows[10][7], '1004'); // shifted from row 10 -> row 11
});

test('PK sync CASE B3 (LAST, expand 1 -> 2): appends cleanly without insertRowsAfter', () => {
  const sheet = makePkSheetFixture();
  const res = gs.syncPkRowsInPlace(
    sheet,
    [10],
    [{ dn: '1004', palletQty: 140 }, { dn: '1004', palletQty: 960 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'expand');
  assert.equal(res.inserted, 1);
  assert.equal(sheet.getLastRow(), 11);
  assert.equal(sheet.rows[9][14], 140);
  assert.equal(sheet.rows[10][14], 960);
  assert.equal(sheet.rows[8][7], '1003');
});

test('PK sync CASE C (MIDDLE, shrink 2 -> 1): deletes extra row bottom-up, pulls neighbors up & clears group color', () => {
  const sheet = makePkSheetFixture();
  sheet.bgs[6][4] = '#D8F3DC';
  sheet.bgs[7][4] = '#D8F3DC';
  const res = gs.syncPkRowsInPlace(
    sheet,
    [7, 8],
    [{ dn: '1002', palletQty: 260 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'shrink');
  assert.equal(res.deleted, 1);
  assert.deepEqual(res.finalIndices, [7]);
  assert.equal(sheet.getLastRow(), 9);
  assert.equal(sheet.rows[5][7], '1001');
  assert.equal(sheet.rows[6][7], 1002); // normalizeDnValue stores numeric DN for VLOOKUP compatibility
  assert.equal(sheet.rows[6][14], 260);
  assert.equal(sheet.rows[7][7], '1003'); // OTHER pulled up from row 9 -> row 8!
  assert.equal(sheet.rows[8][7], '1004'); // LAST pulled up from row 10 -> row 9!
  assert.equal(sheet.bgs[6][4], null);    // group color cleared when back to 1 pallet!
});

test('PK sync CASE D (oldCount = 0 -> newCount = 2): appends at end when DN newly assigned', () => {
  const sheet = makePkSheetFixture();
  const res = gs.syncPkRowsInPlace(
    sheet,
    [],
    [{ dn: '2001', palletQty: 100 }, { dn: '2001', palletQty: 960 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'append');
  assert.equal(res.inserted, 2);
  assert.deepEqual(res.finalIndices, [11, 12]);
  assert.equal(sheet.getLastRow(), 12);
  assert.equal(sheet.rows[10][7], 2001);
  assert.equal(sheet.rows[11][14], 960);
});

test('PK sync CASE E (NON-ADJACENT rows [6, 9] shrink 2 -> 1): deletes row 9 cleanly without disturbing rows 7 & 8', () => {
  const sheet = createMockSheet([
    ['H1'], ['H2'], ['H3'], ['H4'], ['H5'],
    ['', '', '', '', '', '', 'SKU-X', '5001', '', '', '', '', '', '', 200], // row 6
    ['', '', '', '', '', '', 'SKU-Y', '5002', '', '', '', '', '', '', 111], // row 7 (unrelated)
    ['', '', '', '', '', '', 'SKU-Z', '5003', '', '', '', '', '', '', 222], // row 8 (unrelated)
    ['', '', '', '', '', '', 'SKU-X', '5001', '', '', '', '', '', '', 960], // row 9
    ['', '', '', '', '', '', 'SKU-W', '5004', '', '', '', '', '', '', 333], // row 10
  ]);
  const res = gs.syncPkRowsInPlace(
    sheet,
    [6, 9],
    [{ dn: '5001', palletQty: 500 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'shrink');
  assert.equal(res.deleted, 1);
  assert.equal(sheet.getLastRow(), 9);
  assert.equal(sheet.rows[5][14], 500);  // SKU-X updated
  assert.equal(sheet.rows[6][7], '5002'); // SKU-Y intact!
  assert.equal(sheet.rows[7][7], '5003'); // SKU-Z intact!
  assert.equal(sheet.rows[8][7], '5004'); // SKU-W shifted cleanly to row 9!
});

test('PK sync CASE F (NON-ADJACENT rows [6, 8] expand 2 -> 3): keeps middle unrelated row 7 intact', () => {
  const sheet = createMockSheet([
    ['H1'], ['H2'], ['H3'], ['H4'], ['H5'],
    ['', '', '', '', '', '', 'SKU-X', '5001', '', '', '', '', '', '', 200], // row 6
    ['', '', '', '', '', '', 'SKU-Y', '5002', '', '', '', '', '', '', 111], // row 7 (unrelated)
    ['', '', '', '', '', '', 'SKU-X', '5001', '', '', '', '', '', '', 960], // row 8
    ['', '', '', '', '', '', 'SKU-W', '5004', '', '', '', '', '', '', 333], // row 9
  ]);
  const res = gs.syncPkRowsInPlace(
    sheet,
    [6, 8],
    [{ dn: '5001', palletQty: 120 }, { dn: '5001', palletQty: 960 }, { dn: '5001', palletQty: 960 }],
    8, 15, 6,
  );
  assert.equal(res.action, 'expand');
  assert.equal(res.inserted, 1);
  assert.deepEqual(res.finalIndices, [6, 8, 9]);
  assert.equal(sheet.rows[5][14], 120);
  assert.equal(sheet.rows[6][7], '5002'); // SKU-Y untouched!
  assert.equal(sheet.rows[7][14], 960);
  assert.equal(sheet.rows[8][14], 960);
  assert.equal(sheet.rows[9][7], '5004'); // SKU-W shifted to row 10!
});

test('End-to-end invariant: Plan ship qty ALWAYS equals sum of split Check sheet PK pallets', () => {
  const a1Map = buildA1Map([
    { id: 'a1', model: 'CGY4', sku: 'GA12136-GB', ct: 10, boxPerLayer: 16, layerPerPallet: 6, palletSize: '1200x1000' },
  ]);
  for (const qty of [260, 960, 970, 1920, 2100, 10, 1]) {
    const plan = computePlanShipRow(
      { id: 'p1', shipDate: '2027-01-09', sku: 'GA12136-GB', qty, dn: '86831763', remark: 'CP4A.261205.008.B2', country: 'NL', forwarder: 'DSV', ncuCu: 'CU' },
      a1Map,
    );
    const pkRows = generateCheckSheetRows([plan], a1Map, {});
    const sumPk = pkRows.reduce((s, r) => s + r.palletQty, 0);
    assert.equal(sumPk, qty, `Invariant violated for qty=${qty}: sumPk=${sumPk}`);
  }
});
