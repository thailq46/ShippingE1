import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';

const ROOT = process.cwd();
const GAS_SRC = fs.readFileSync(path.join(ROOT, 'apps-script/OrderPacking.gs'), 'utf8');

function createMockSheet(name, rows, formulas = [], formats = []) {
  const data = rows.map((r) => [...r]);
  const fData = formulas.map((r) => [...r]);
  const fmtData = formats.map((r) => [...r]);
  const setFormatCalls = [];
  const ensure = (arr, r, c, fill = '') => {
    while (arr.length < r) arr.push([]);
    while (arr[r - 1].length < c) arr[r - 1].push(fill);
  };
  return {
    _data: data,
    _formulas: fData,
    _formats: fmtData,
    _setFormatCalls: setFormatCalls,
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    getMaxRows: () => Math.max(data.length + 50, 100),
    getMaxColumns: () => 30,
    setFrozenRows() {},
    setColumnWidth() {},
    getRange: (r, c, nr = 1, nc = 1) => ({
      getValues: () =>
        Array.from({length: nr}, (_, i) =>
          Array.from({length: nc}, (__, j) => data[r - 1 + i]?.[c - 1 + j] ?? ''),
        ),
      getFormulas: () =>
        Array.from({length: nr}, (_, i) =>
          Array.from({length: nc}, (__, j) => fData[r - 1 + i]?.[c - 1 + j] ?? ''),
        ),
      getNumberFormat: () => fmtData[r - 1]?.[c - 1] ?? 'General',
      setValues: (vals) => {
        for (let i = 0; i < vals.length; i += 1) {
          ensure(data, r + i, c + vals[i].length - 1);
          for (let j = 0; j < vals[i].length; j += 1) {
            data[r - 1 + i][c - 1 + j] = vals[i][j];
          }
        }
      },
      setFormula(f) {
        ensure(fData, r, c);
        fData[r - 1][c - 1] = f;
        return this;
      },
      setNumberFormat(fmt) {
        setFormatCalls.push({r, c, nr, nc, fmt});
        for (let i = 0; i < nr; i += 1) {
          ensure(fmtData, r + i, c + nc - 1);
          for (let j = 0; j < nc; j += 1) {
            fmtData[r - 1 + i][c - 1 + j] = fmt;
          }
        }
        return this;
      },
      getBackground: () => '',
      setBackground() { return this; },
      setBackgrounds() { return this; },
      setFontColor() { return this; },
      setBorder() { return this; },
      copyTo(target) {
        const srcFormula = fData[r - 1]?.[c - 1] ?? '';
        if (srcFormula) {
          // Stamp copied formula into target range
          target.setFormula?.(srcFormula);
        }
      },
    }),
  };
}

function loadSandbox(ss = null) {
  const sandbox = {
    console, Date, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error,
    parseInt, parseFloat, isNaN, isFinite,
    Logger: {log() {}},
    Utilities: {formatDate: () => '2027-01-05'},
    PropertiesService: {
      getScriptProperties: () => ({getProperty: () => ''}),
    },
    LockService: {
      getScriptLock: () => ({tryLock: () => true, releaseLock: () => {}}),
    },
    SpreadsheetApp: {
      CopyPasteType: {PASTE_FORMULA: 'PASTE_FORMULA'},
      openById: () => ss,
      getActiveSpreadsheet: () => ss,
      flush: () => {},
    },
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: (t) => ({getContent: () => t, setMimeType() { return this; }}),
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(GAS_SRC, sandbox, {filename: 'OrderPacking.gs'});
  return sandbox;
}

test('detectPkInputCols auto-detects M (13) on 4CS4, O (15) on CGY4, and excludes Hộp trống/có hàng/Tổng/Cân nặng/SL check lại', () => {
  const sandbox = loadSandbox();

  // Exact 4CS4 Check sheet PK row 5 header layout (screenshot verified!)
  const header4cs4 = [
    'PHÂN JP', 'Tình trạng', 'Phân loại JP', 'NO', 'Date / Ngày', 'Model', 'Mã hàng',
    '銷單號碼 DN', 'Remark', 'Type', 'Fowarder', 'THỊ TRƯỜNG',
    '數量 Số lượng Pallet', '空箱 Hộp trống', '實物件數 Hộp có hàng', '總件數 Tổng số hộp',
    '貨物重量 cân nặng', '棧板號碼 > Pallet/Carton', 'Tạo vị trí', 'đổi vị trí', 'Gửi DC',
    'SL check lại', 'Bin DN Ifuse',
  ];
  const pk4cs4 = createMockSheet('Check sheet PK', [[], [], [], [], header4cs4]);
  const res4cs4 = JSON.parse(JSON.stringify(sandbox.detectPkInputCols(pk4cs4, 6, 8, 15)));
  assert.deepEqual(res4cs4, {colDn: 8, colQty: 13});

  // CGY4 layout where Số lượng Pallet sits at O (col 15)
  const headerCgy4 = [...header4cs4];
  headerCgy4.splice(12, 0, 'Extra1', 'Extra2');
  const pkCgy4 = createMockSheet('Check sheet PK', [[], [], [], [], headerCgy4]);
  const resCgy4 = JSON.parse(JSON.stringify(sandbox.detectPkInputCols(pkCgy4, 6, 8, 13)));
  assert.deepEqual(resCgy4, {colDn: 8, colQty: 15});

  // Unrecognized headers safely fall back to _AppConfig defaults
  const pkFallback = createMockSheet('Check sheet PK', [[], [], [], [], ['A', 'B', 'C']]);
  const resFallback = JSON.parse(JSON.stringify(sandbox.detectPkInputCols(pkFallback, 6, 8, 15)));
  assert.deepEqual(resFallback, {colDn: 8, colQty: 15});
});

test('findLastDataRowByCols ignoreZero skips trailing #N/A / 0 formula rows on 4CS4', () => {
  const sandbox = loadSandbox();
  const rows = [
    [], [], [], [], [],
    ['GA1', true, 24, 1, '2027-01-02', '4CS4', 'GA1', 86830022, 'CP4A', 10, 'DSV', 'NL', 960, 0, 96, 96],
    // Pre-filled empty formula rows returning 0 / #N/A (no DN!)
    ['-', '-', '-', 2, '-', '-', '-', '', '#N/A', '-', '-', '-', '', '-', '-', 0],
    ['-', '-', '-', 3, '-', '-', '-', '', '#N/A', '-', '-', '-', '', '-', '-', 0],
  ];
  const sh = createMockSheet('Check sheet PK', rows);
  // Checking DN col (8) with ignoreZero returns row 6 (NOT row 8!)
  assert.equal(sandbox.findLastDataRowByCols(sh, [8], 6, {ignoreZero: true}), 6);
  // Checking formula col (16) with ignoreZero ALSO returns row 6 (ignores 0!)
  assert.equal(sandbox.findLastDataRowByCols(sh, [16], 6, {ignoreZero: true}), 6);
});

test('appendOrderPacking on 4CS4 writes palletQty to M (13), NOT O (15), skips empty #N/A rows, and preserves Date format', () => {
  const header4cs4 = [
    'PHÂN JP', 'Tình trạng', 'Phân loại JP', 'NO', 'Date / Ngày', 'Model', 'Mã hàng',
    '銷單號碼 DN', 'Remark', 'Type', 'Fowarder', 'THỊ TRƯỜNG',
    '數量 Số lượng Pallet', '空箱 Hộp trống', '實物件數 Hộp có hàng', '總件數 Tổng số hộp',
    '貨物重量 cân nặng', '棧板號碼 > Pallet/Carton',
  ];
  const pkRows = [
    [], [], [], [], header4cs4,
    // Row 6: last real row (DN = 86830022, M = 960)
    ['GA1', true, 24, 1, 46389, '4CS4', 'GA1', 86830022, 'CP4A', 10, 'DSV', 'NL', 960, 0, 96, 96, 5.2],
    // Row 7 & 8: empty pre-formatted formula rows with #N/A and 0
    ['-', '-', '-', 2, '-', '-', '-', '', '#N/A', '-', '-', '-', '', '-', '-', 0, ''],
    ['-', '-', '-', 3, '-', '-', '-', '', '#N/A', '-', '-', '-', '', '-', '-', 0, ''],
  ];
  const pkFormulas = [
    [], [], [], [], [],
    ['=G6', '=TRUE', '=3', '=ROW()-5', '=VLOOKUP(H6,Plan!A:D,4,0)', '=F6', '=G6', '', '=VLOOKUP(H6,Plan!A:K,11,0)', '=10', '=K6', '=L6', '', '=P6-O6', '=M6/J6', '=N6+O6', '=P6/18'],
    [], [],
  ];
  const pkFormats = [
    [], [], [], [], [],
    ['', '', '', '0', 'd/m/yyyy', '', '', '0', '@', '0', '', '', '#,##0', '#,##0', '#,##0', '#,##0', '0.00'],
    [], [],
  ];
  const pkSheet = createMockSheet('Check sheet PK', pkRows, pkFormulas, pkFormats);
  const planSheet = createMockSheet('Plan ship', [
    [],
    ['Key', 'W', 'SD', 'Ship Date', 'M', 'MD', 'F', 'SKU', 'QTY', 'DN', 'REMARK', 'Country', 'Forwarder'],
    ['K1', 'W01', '', '2027-01-02', '4CS4', '4CS4', '', 'GA1', 960, 86830022, 'CP4A', 'NL', 'DSV'],
  ]);
  const ss = {
    getId: () => 'SS_4CS4',
    getName: () => 'P26 4CS4 Order Packing',
    getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh',
    getSheetByName: (n) => (n === 'Plan ship' ? planSheet : n === 'Check sheet PK' ? pkSheet : null),
    getSheets: () => [planSheet, pkSheet],
  };

  const sandbox = loadSandbox(ss);
  const res = JSON.parse(
    sandbox
      .doPost({
        postData: {
          contents: JSON.stringify({
            action: 'appendOrderPacking',
            source: 'dcImport',
            // Default CGY4 _AppConfig mapping pointing palletQty to O (15) — must auto-correct to M (13) on 4CS4!
            columnMapping: {
              pkDest: {sheetName: 'Check sheet PK', minDataRow: 6, dn: 'H', palletQty: 'O'},
            },
            planRows: [{shipDate: '2027-01-05', sku: 'GA11581-US', qty: 1200, dn: '86831751'}],
            pkRows: [{sku: 'GA11581-US', dn: '86831751', palletQty: 1200}],
          }),
        },
      })
      .getContent(),
  );

  assert.equal(res.ok, true, JSON.stringify(res));
  assert.equal(res.data.pkStartRow, 7, 'Must append right after last DN row (6 -> 7), NOT after blank #N/A rows (9)!');
  assert.equal(pkSheet._data[6][7], 86831751, 'DN must be written to column H (8)');
  assert.equal(pkSheet._data[6][12], 1200, 'palletQty MUST be written to column M (13 = Số lượng Pallet)');
  assert.notEqual(pkSheet._data[6][14], 1200, 'Column O (Hộp có hàng) MUST NOT be overwritten with palletQty!');

  // Date format d/m/yyyy must be copied to E7!
  const dateFmtCall = pkSheet._setFormatCalls.find((c) => c.r === 7 && c.c === 5);
  assert.ok(dateFmtCall && dateFmtCall.fmt === 'd/m/yyyy', 'Date column E7 must receive d/m/yyyy number format!');
});
