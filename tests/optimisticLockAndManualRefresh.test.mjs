import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';

const rootDir = path.resolve(import.meta.dirname, '..');
const gsSrc = fs.readFileSync(
  path.join(rootDir, 'apps-script/OrderPacking.gs'),
  'utf8',
);
const storeSrc = fs.readFileSync(
  path.join(rootDir, 'src/hooks/useOrderPackingStore.js'),
  'utf8',
);
const syncSrc = fs.readFileSync(
  path.join(rootDir, 'src/services/orderPackingSync.js'),
  'utf8',
);
const pageSrc = fs.readFileSync(
  path.join(rootDir, 'src/pages/OrderPackingPage.jsx'),
  'utf8',
);

function createMockA1Sheet(initialRows, colCount = 17) {
  const rows = initialRows.map((r) => {
    const arr = new Array(colCount).fill('');
    for (let i = 0; i < r.length; i++) arr[i] = r[i];
    return arr;
  });
  return {
    rows,
    getLastRow: () => rows.length,
    getLastColumn: () => colCount,
    getRange: (startRow, startCol, numRows = 1, numCols = 1) => ({
      getValue: () => rows[startRow - 1]?.[startCol - 1] ?? '',
      getValues: () =>
        Array.from({ length: numRows }, (_, r) =>
          Array.from(
            { length: numCols },
            (__, c) => rows[startRow - 1 + r]?.[startCol - 1 + c] ?? '',
          ),
        ),
      getFormulas: () =>
        Array.from({ length: numRows }, () => new Array(numCols).fill('')),
      setValue: (v) => {
        while (rows.length < startRow) rows.push(new Array(colCount).fill(''));
        rows[startRow - 1][startCol - 1] = v;
      },
      setValues: (vals) => {
        for (let r = 0; r < vals.length; r++) {
          while (rows.length < startRow + r) rows.push(new Array(colCount).fill(''));
          for (let c = 0; c < vals[r].length; c++) {
            rows[startRow - 1 + r][startCol - 1 + c] = vals[r][c];
          }
        }
      },
    }),
  };
}

function loadGs() {
  const sandbox = {
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    Date,
    RegExp,
    Math,
    Error,
    isFinite,
    isNaN,
    parseInt,
    parseFloat,
    SpreadsheetApp: {
      CopyPasteType: { PASTE_FORMULA: 'PASTE_FORMULA' },
      flush: () => {},
    },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: () => '' }),
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (t) => ({ setMimeType: () => t }),
    },
    LockService: {
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      computeHmacSha256Signature: () => [],
      base64EncodeWebSafe: () => '',
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(gsSrc, sandbox);
  return sandbox;
}

test('Manual refresh mode: auto-refresh polling, focus-refresh, and S:AJ checkbox are removed', () => {
  assert.doesNotMatch(storeSrc, /autoRefreshSec/);
  assert.doesNotMatch(storeSrc, /refreshOnFocus/);
  assert.doesNotMatch(storeSrc, /visibilitychange/);
  assert.doesNotMatch(storeSrc, /window\.setInterval/);

  assert.doesNotMatch(pageSrc, /autoRefreshSec/);
  assert.doesNotMatch(pageSrc, /refreshOnFocus/);
  assert.doesNotMatch(pageSrc, /Tự động làm mới \(Auto-refresh\)/);
  assert.doesNotMatch(pageSrc, /Tự làm mới khi quay lại tab này/);
  assert.doesNotMatch(pageSrc, /Giữ dữ liệu check kho \(S:AJ\)/);
  assert.doesNotMatch(pageSrc, /gsKeepOverrides/);
});

test('detectPlanRowConflict detects stale edits, ignores formatting differences, and returns exact diffs', () => {
  const gs = loadGs();

  const currentOnSheet = {
    shipDate: '2027-01-05',
    sku: 'GA10869-CA',
    qty: 500,
    dn: '86831707',
    remark: 'CP4A.001 | [Sửa SL: 260→500]',
    country: 'CA',
    forwarder: 'DGF',
    ncuCu: 'CU',
  };

  // Exact match (with extra spaces, NBSP, lowercase, string number) -> NO false conflict
  const noConflict = gs.detectPlanRowConflict(
    currentOnSheet,
    {
      shipDate: ' 2027-01-05 ',
      sku: ' ga10869-ca ',
      qty: '500',
      dn: '86831707\u00A0',
      remark: 'CP4A.001 | [Sửa SL: 260→500]',
      country: 'ca',
      forwarder: ' DGF ',
      ncuCu: 'cu',
    },
    440,
  );
  assert.equal(noConflict, null);

  // Admin 1 opened row when qty was 260 & remark was 'CP4A.001'; Admin 2 already saved 500
  const conflict = gs.detectPlanRowConflict(
    currentOnSheet,
    {
      shipDate: '2027-01-05',
      sku: 'GA10869-CA',
      qty: 260,
      dn: '86831707',
      remark: 'CP4A.001',
      country: 'CA',
      forwarder: 'DGF',
      ncuCu: 'CU',
    },
    440,
  );
  assert.ok(conflict);
  assert.equal(conflict.target, 'plan');
  assert.equal(conflict.rowNumber, 440);
  const plainDiffs = JSON.parse(JSON.stringify(conflict.diffs));
  assert.deepEqual(plainDiffs, [
    { field: 'qty', label: "Q'ty", expected: 260, actual: 500 },
    {
      field: 'remark',
      label: 'Remark',
      expected: 'CP4A.001',
      actual: 'CP4A.001 | [Sửa SL: 260→500]',
    },
  ]);
  assert.equal(conflict.latestRow.qty, 500);
});

test('upsertA1RowOnSheet blocks stale concurrent update with ROW_CONFLICT and allows forceOverwrite', () => {
  const gs = loadGs();
  const sheet = createMockA1Sheet([
    ['Title'],
    [
      'TT',
      'Model',
      'SKU',
      'CT',
      'Box/layer',
      'Layer/pallet',
      'Box/PL',
      "Q'ty/pallet",
      'Box size',
      'Thùng trống',
      'Nắp',
      'Vách',
      'Góc trên 1',
      'Góc trên 2',
      'Góc cạnh',
      'Pallet size',
      'Note',
    ],
    [1, 'CGY4', 'GA12131-GBA', 10, 24, 4, 96, 960, '', '', '', '', '', '', '', 'Pallet gỗ 1200x1000', ''],
  ]);

  // Admin 2 already changed CT 10 -> 12 on Google Sheets
  sheet.rows[2][3] = 12;

  // Admin 1 submits update with stale snapshot (ct: 10) -> BLOCKED!
  const blocked = gs.upsertA1RowOnSheet(
    sheet,
    'update',
    {
      sku: 'GA12131-GBA',
      expected: {
        model: 'CGY4',
        sku: 'GA12131-GBA',
        ct: 10,
        boxPerLayer: 24,
        layerPerPallet: 4,
      },
    },
    {
      model: 'CGY4',
      sku: 'GA12131-GBA',
      ct: 15,
      boxPerLayer: 24,
      layerPerPallet: 4,
      palletSize: 'Pallet gỗ 1200x1000',
    },
    { forceOverwrite: false },
  );
  assert.equal(blocked.ok, false);
  assert.equal(blocked.error, 'ROW_CONFLICT');
  assert.equal(blocked.conflict.target, 'a1');
  assert.equal(blocked.conflict.diffs[0].field, 'ct');
  assert.equal(blocked.conflict.diffs[0].expected, 10);
  assert.equal(blocked.conflict.diffs[0].actual, 12);
  assert.equal(sheet.rows[2][3], 12); // Admin 2's value MUST NOT be overwritten!

  // Admin 1 explicitly confirms "Vẫn ghi đè" -> succeeds
  const forced = gs.upsertA1RowOnSheet(
    sheet,
    'update',
    {
      sku: 'GA12131-GBA',
      expected: {
        model: 'CGY4',
        sku: 'GA12131-GBA',
        ct: 10,
        boxPerLayer: 24,
        layerPerPallet: 4,
      },
    },
    {
      model: 'CGY4',
      sku: 'GA12131-GBA',
      ct: 15,
      boxPerLayer: 24,
      layerPerPallet: 4,
      palletSize: 'Pallet gỗ 1200x1000',
    },
    { forceOverwrite: true },
  );
  assert.equal(forced.ok, true);
  assert.equal(sheet.rows[2][3], 15);

  // Fresh matching snapshot (even with string '15' & lowercase model) -> succeeds cleanly
  const fresh = gs.upsertA1RowOnSheet(
    sheet,
    'update',
    {
      sku: 'GA12131-GBA',
      expected: {
        model: 'cgy4',
        sku: 'ga12131-gba',
        ct: '15',
        boxPerLayer: '24',
        layerPerPallet: '4',
      },
    },
    {
      model: 'CGY4',
      sku: 'GA12131-GBA',
      ct: 15,
      boxPerLayer: 25,
      layerPerPallet: 4,
      palletSize: 'Pallet gỗ 1200x1000',
    },
  );
  assert.equal(fresh.ok, true);
  assert.equal(sheet.rows[2][4], 25);
});

test('Frontend sync, store, and page wire ROW_CONFLICT and ConfirmDialog overwrite/reload flow', () => {
  assert.match(syncSrc, /if \(code\.includes\('ROW_CONFLICT'\)\)/);
  assert.match(syncSrc, /if \(json\.conflict\) err\.conflict = json\.conflict;/);
  assert.match(syncSrc, /forceOverwrite:\s*Boolean\(forceOverwrite\)/);

  assert.match(storeSrc, /if \(err\?\.code === 'ROW_CONFLICT'\)/);
  assert.match(pageSrc, /Dữ liệu Plan ship vừa bị người khác sửa/);
  assert.match(pageSrc, /Dữ liệu Master A1 vừa bị người khác sửa/);
  assert.match(pageSrc, /Tải lại dữ liệu mới/);
  assert.match(pageSrc, /Vẫn ghi đè/);
});
