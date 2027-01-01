import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import * as XLSX from 'xlsx';
import {
  DEFAULT_COLUMN_MAPPING,
  buildA1Map,
  buildMultiPalletColorMap,
  computePlanShipRow,
  parseDcShipmentFile,
  splitQtyIntoPallets,
  validateAndNormalizePlanRowInput,
} from '../src/services/orderPacking.js';
import { buildPkCopyPayload } from '../src/utils/pkCopyHelpers.js';
import { inferNotificationType } from '../src/utils/notificationHelpers.js';

const P26_FILES = {
  CGY4: 'C:/Users/xinph/.gemini/antigravity/brain/fa77ae7f-50eb-4910-904d-ab0a3a0e02eb/.user_uploaded/media_1798799923069_47facc7f.xlsm',
  PKK4: 'C:/Users/xinph/.gemini/antigravity/brain/fa77ae7f-50eb-4910-904d-ab0a3a0e02eb/.user_uploaded/media_1798799924730_f37cfe3a.xlsm',
  '4CS4': 'C:/Users/xinph/.gemini/antigravity/brain/fa77ae7f-50eb-4910-904d-ab0a3a0e02eb/.user_uploaded/media_1798799927108_7e9c4db6.xlsm',
};

const HAS_REAL_FILES = Object.values(P26_FILES).every((p) => fs.existsSync(p));

function loadRealBuffer(path) {
  const buf = fs.readFileSync(path);
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function makeWorkbookArrayBuffer(sheets) {
  const wb = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheets)) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return out;
}

// =========================================================================
// 1. REAL P26 SHIPMENT FILES (CGY4, PKK4, 4CS4)
// =========================================================================
test('Real P26 DC files: CGY4, PKK4, 4CS4 parse completely with 0 dropped rows & valid totals', { skip: !HAS_REAL_FILES }, () => {
  const expected = {
    CGY4: { rows: 1388, totalQty: 1256854, jpRows: 90, emptyCountry: 31, emptyFwd: 0 },
    PKK4: { rows: 988, totalQty: 753314, jpRows: 30, emptyCountry: 0, emptyFwd: 4 },
    '4CS4': { rows: 1064, totalQty: 1540029, jpRows: 185, emptyCountry: 0, emptyFwd: 0 },
  };

  const allIds = new Set();
  let combinedRows = 0;
  let combinedQty = 0;

  for (const [model, exp] of Object.entries(expected)) {
    const t0 = performance.now();
    const parsed = parseDcShipmentFile(loadRealBuffer(P26_FILES[model]), `${model}.xlsm`, DEFAULT_COLUMN_MAPPING);
    const ms = performance.now() - t0;

    assert.equal(parsed.sheetName, 'Shipping plan', `${model} should detect Shipping plan sheet`);
    assert.equal(parsed.headerRow, 6, `${model} header should be row 6`);
    assert.equal(parsed.rows.length, exp.rows, `${model} row count mismatch`);
    assert.ok(ms < 5000, `${model} parsed too slowly: ${Math.round(ms)}ms`);

    const sumQty = parsed.rows.reduce((s, r) => s + r.qty, 0);
    assert.equal(sumQty, exp.totalQty, `${model} total qty mismatch`);
    assert.equal(parsed.rows.filter((r) => r.country === 'JP').length, exp.jpRows, `${model} JP row count`);
    assert.equal(parsed.rows.filter((r) => !r.country).length, exp.emptyCountry, `${model} empty country count`);
    assert.equal(parsed.rows.filter((r) => !r.forwarder).length, exp.emptyFwd, `${model} empty forwarder count`);

    for (const r of parsed.rows) {
      assert.ok(!allIds.has(r.id), `Duplicate generated row id across models: ${r.id}`);
      allIds.add(r.id);
      assert.ok(Number.isInteger(r.qty) && r.qty > 0, `${model} row ${r.sourceRow} invalid qty: ${r.qty}`);
      const check = validateAndNormalizePlanRowInput(r, { allowEmptyDn: true });
      assert.equal(check.ok, true, `${model} row ${r.sourceRow} failed validator: ${JSON.stringify(check.errors)}`);
    }

    combinedRows += parsed.rows.length;
    combinedQty += sumQty;
  }

  assert.equal(combinedRows, 3440);
  assert.equal(combinedQty, 3550197);
});

test('Real P26 PKK4: custom mapping switches remark from SW (20-digit SSCC) to Remark (sub6)', { skip: !HAS_REAL_FILES }, () => {
  const ab = loadRealBuffer(P26_FILES.PKK4);

  const defaultParsed = parseDcShipmentFile(ab, 'PKK4.xlsm', DEFAULT_COLUMN_MAPPING);
  assert.ok(defaultParsed.rows.some((r) => /^\d{20}$/.test(r.remark)), 'Default mapping pulls 20-digit SSCC from SW');

  const customMapping = {
    ...DEFAULT_COLUMN_MAPPING,
    dcSource: { ...DEFAULT_COLUMN_MAPPING.dcSource, remark: 'Remark' },
  };
  const customParsed = parseDcShipmentFile(ab, 'PKK4.xlsm', customMapping);
  assert.ok(customParsed.rows.some((r) => /^sub6$/i.test(r.remark)), 'Custom mapping should pull "sub6" from Remark col');
  assert.ok(!customParsed.rows.some((r) => /^\d{20}$/.test(r.remark)), 'Custom mapping should NOT pull SSCC from SW');
});

test('Real P26 pallet-split math conserves 100% quantity across all 3,409 spec-complete rows', { skip: !HAS_REAL_FILES }, () => {
  let checkedTotal = 0;
  for (const [model, filePath] of Object.entries(P26_FILES)) {
    const wb = XLSX.read(fs.readFileSync(filePath), {
      type: 'buffer',
      sheets: ['Shipping plan'],
      cellFormula: false, cellStyles: false, cellHTML: false, bookVBA: false, cellDates: true,
    });
    const ws = wb.Sheets['Shipping plan'];
    let maxR = 0, maxC = 0;
    for (const k of Object.keys(ws || {})) {
      if (k[0] === '!') continue;
      const cell = XLSX.utils.decode_cell(k);
      if (cell.r > maxR) maxR = cell.r;
      if (cell.c > maxC) maxC = cell.c;
    }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    const hdr = rows[5].map((h) => String(h || '').replace(/\r?\n/g, ' ').trim());
    const colQty = hdr.findIndex((h) => /SHIPPING\s*QTY/i.test(h));
    const colPcsPl = hdr.findIndex((h) => /Pcs\/full pallet/i.test(h));

    for (let r = 6; r < rows.length; r++) {
      const qty = Number(String(rows[r][colQty] || '').replace(/,/g, ''));
      const cap = Number(rows[r][colPcsPl]);
      if (!(qty > 0 && cap > 0)) continue;
      const parts = splitQtyIntoPallets(qty, cap);
      const sum = parts.reduce((s, p) => s + p.qty, 0);
      assert.equal(sum, qty, `${model} row ${r + 1} pallet sum mismatch`);
      if (parts.length > 1 && !parts[0].isFull) {
        assert.ok(parts.slice(1).every((p) => p.isFull), `${model} row ${r + 1}: loose pallet must come first`);
      }
      checkedTotal++;
    }
  }
  assert.ok(checkedTotal >= 3400, `Expected >= 3400 checked rows, got ${checkedTotal}`);
});

test('Real P26 4CS4 & CGY4 special market/mix values survive parsing and filtering', { skip: !HAS_REAL_FILES }, () => {
  const cgy4 = parseDcShipmentFile(loadRealBuffer(P26_FILES.CGY4), 'CGY4.xlsm', DEFAULT_COLUMN_MAPPING);
  assert.ok(cgy4.rows.some((r) => r.ncuCu.includes('CU+NCU')), 'CGY4 mix label must be preserved');

  const cs4 = parseDcShipmentFile(loadRealBuffer(P26_FILES['4CS4']), '4CS4.xlsm', DEFAULT_COLUMN_MAPPING);
  assert.ok(cs4.rows.some((r) => r.country === 'HK2'), '4CS4 HK2 country must be preserved');
  assert.ok(cs4.rows.some((r) => r.ncuCu === 'NCU + CU'), '4CS4 "NCU + CU" label must be preserved');
});

// =========================================================================
// 2. COLUMN RENAME / REORDER / DECOY / MISSING REQUIRED COLUMNS
// =========================================================================
test('parseDcShipmentFile handles completely reordered & renamed columns with decoy headers', () => {
  const ab = makeWorkbookArrayBuffer({
    'Export Plan P27': [
      ['Metadata row'],
      ['PO date', 'GPS qty', 'SKU Type', 'Delivery No', 'Ghi chú', 'Số lượng xuất', 'Carrier X', 'Thị trường đích', 'Loại CU', 'Ngày xuất', 'Mã SP'],
      ['2027-01-01', 99999, 'DECOY', '86900001', 'Note A', '1,250', 'DHL Express', 'JP', 'NCU + CU', '2027-01-10', 'GA99999-CA'],
      ['2027-01-01', 88888, 'DECOY', '86900002', 'Note B', 500, 'DSV', 'HK2', '7/12 CU+NCU', '2027-01-11', 'GA99998-GB'],
    ],
  });
  const mapping = {
    dcSource: {
      shipDate: 'Ngày xuất',
      sku: 'Mã SP',
      qty: 'Số lượng xuất',
      dn: 'Delivery No',
      remark: 'Ghi chú',
      country: 'Thị trường đích',
      forwarder: 'Carrier X',
      ncuCu: 'Loại CU',
    },
  };
  const parsed = parseDcShipmentFile(ab, 'P27_renamed.xlsx', mapping);
  assert.equal(parsed.sheetName, 'Export Plan P27');
  assert.equal(parsed.rows.length, 2);
  assert.deepEqual(
    {
      dn: parsed.rows[0].dn,
      sku: parsed.rows[0].sku,
      qty: parsed.rows[0].qty,
      shipDate: parsed.rows[0].shipDate,
      country: parsed.rows[0].country,
      forwarder: parsed.rows[0].forwarder,
      ncuCu: parsed.rows[0].ncuCu,
      remark: parsed.rows[0].remark,
    },
    {
      dn: '86900001',
      sku: 'GA99999-CA',
      qty: 1250,
      shipDate: '2027-01-10',
      country: 'JP',
      forwarder: 'DHL Express',
      ncuCu: 'NCU + CU',
      remark: 'Note A',
    },
  );
});

test('parseDcShipmentFile throws explicit error when required columns are missing', () => {
  const noQty = makeWorkbookArrayBuffer({
    'Shipping plan': [
      ['Ship Date', 'GPN', 'DN'],
      ['2027-01-05', 'GA12345-US', '86800001'],
    ],
  });
  assert.throws(() => parseDcShipmentFile(noQty, 'bad.xlsx', DEFAULT_COLUMN_MAPPING), /thiếu|cột|qty/i);

  const noSku = makeWorkbookArrayBuffer({
    'Shipping plan': [
      ['Ship Date', 'SHIPPING QTY', 'DN'],
      ['2027-01-05', 100, '86800001'],
    ],
  });
  assert.throws(() => parseDcShipmentFile(noSku, 'bad2.xlsx', DEFAULT_COLUMN_MAPPING), /thiếu|cột|sku|gpn|mã hàng/i);
});

// =========================================================================
// 3. COMPUTE PLAN SHIP (-JP LOOKUP), PALLET COLORS & PK COPY PAYLOAD
// =========================================================================
test('computePlanShipRow prefers -JP spec for JP rows and falls back cleanly without double suffix', () => {
  const a1Map = buildA1Map([
    { model: 'P26', sku: 'GA10869-CA', ct: 10, boxPerLayer: 38, layerPerPallet: 3, palletSize: 'Pallet 1200x1000' },
    { model: 'P26', sku: 'GA10869-CA-JP', ct: 10, boxPerLayer: 30, layerPerPallet: 3, palletSize: 'Pallet JP 1100x1100' },
    { model: 'P26', sku: 'GA10870-CA', ct: 10, boxPerLayer: 40, layerPerPallet: 3, palletSize: 'Pallet 1200x1000' },
  ]);

  const jpExact = computePlanShipRow({
    id: '1', shipDate: '2027-01-05', sku: 'GA10869-CA', qty: 1800, dn: '86801', country: 'JP', forwarder: 'Nippon Express', ncuCu: 'CU',
  }, a1Map);
  assert.equal(jpExact.keySku, 'GA10869-CA-JP');
  assert.equal(jpExact.hasJpSpec, true);
  assert.equal(jpExact.usedJpFallback, false);
  assert.equal(jpExact.palletSize, 'Pallet JP 1100x1100');
  assert.equal(jpExact.qtyPerFullPL, 900);

  const jpFallback = computePlanShipRow({
    id: '2', shipDate: '2027-01-05', sku: 'GA10870-CA', qty: 1200, dn: '86802', country: 'JP', forwarder: 'Nippon Express', ncuCu: 'CU',
  }, a1Map);
  assert.equal(jpFallback.keySku, 'GA10870-CA-JP');
  assert.equal(jpFallback.hasJpSpec, false);
  assert.equal(jpFallback.usedJpFallback, true);
  assert.equal(jpFallback.qtyPerFullPL, 1200);
});

test('buildPkCopyPayload preserves exact pallet group colors starting from Ngày rightwards', () => {
  const pkRows = [
    { id: 'p1', shipDate: '2027-01-05', week: 'W01', sku: 'GA10869-US', dn: '86801', model: 'CGY4', modelDes: 'CGY4-US', remark: '', country: 'US', forwarder: 'DGF', palletQty: 200, ct: 10, filledBoxes: 20, emptyBoxes: 94, totalBoxes: 114, layerLabel: 'Non Full Pallet', palletSize: '1200x1000', emptyBoxDim: '', lidDim: '', sleeveDim: '', cornerTop1Dim: '', cornerTop2Dim: '', cornerSideDim: '' },
    { id: 'p2', shipDate: '2027-01-05', week: 'W01', sku: 'GA10869-US', dn: '86801', model: 'CGY4', modelDes: 'CGY4-US', remark: '', country: 'US', forwarder: 'DGF', palletQty: 1140, ct: 10, filledBoxes: 114, emptyBoxes: 0, totalBoxes: 114, layerLabel: '-', palletSize: '1200x1000', emptyBoxDim: '', lidDim: '', sleeveDim: '', cornerTop1Dim: '', cornerTop2Dim: '', cornerSideDim: '' },
  ];
  const colorMap = buildMultiPalletColorMap(pkRows);
  const payload = buildPkCopyPayload(pkRows, colorMap);
  const groupKey = 'GA10869-US|86801';
  const groupHex = colorMap.get(groupKey);
  assert.ok(groupHex, 'Multi-pallet group must receive a highlight color');
  assert.match(payload.html, new RegExp(groupHex.replace('#', '#?'), 'i'));
  assert.ok(!payload.html.includes('<th>NO</th>'), 'Copied columns must start from Ngày rightwards (exclude NO)');
});

// =========================================================================
// 4. BACKEND REGRESSION: DUPLICATE (SKU + DN) ON PKK4 & 4CS4
// =========================================================================
function createSimpleMockSheet(name, initialRows) {
  const rows = initialRows.map((r) => [...r]);
  const ensure = (r, c) => {
    while (rows.length < r) rows.push([]);
    while (rows[r - 1].length < c) rows[r - 1].push('');
  };
  const makeRange = (row, col, numRows = 1, numCols = 1) => ({
    getValue() { ensure(row, col); return rows[row - 1][col - 1]; },
    getValues() {
      const out = [];
      for (let r = 0; r < numRows; r++) {
        const line = [];
        for (let c = 0; c < numCols; c++) { ensure(row + r, col + c); line.push(rows[row + r - 1][col + c - 1]); }
        out.push(line);
      }
      return out;
    },
    getDisplayValues() { return this.getValues().map((l) => l.map((v) => String(v ?? ''))); },
    setValue(v) { ensure(row, col); rows[row - 1][col - 1] = v; return this; },
    setValues(vals) {
      for (let r = 0; r < vals.length; r++) {
        for (let c = 0; c < vals[r].length; c++) { ensure(row + r, col + c); rows[row + r - 1][col + c - 1] = vals[r][c]; }
      }
      return this;
    },
    getFormulas() { return Array.from({ length: numRows }, () => Array(numCols).fill('')); },
    getFormulasR1C1() { return this.getFormulas(); },
    setFormulaR1C1() { return this; },
    setNumberFormat() { return this; },
    setBackground() { return this; },
    setFontWeight() { return this; },
    copyTo(target) { target.setValues(this.getValues()); },
  });
  return {
    _rows: rows,
    getName: () => name,
    getLastRow: () => rows.length,
    getLastColumn: () => rows.reduce((m, r) => Math.max(m, r.length), 0),
    getMaxRows: () => Math.max(rows.length + 20, 50),
    getMaxColumns: () => 30,
    getRange: makeRange,
    insertRowsAfter(afterRow, count) { for (let i = 0; i < count; i++) rows.splice(afterRow, 0, []); },
    deleteRows(startRow, count) { rows.splice(startRow - 1, count); },
    setFrozenRows() {},
    setColumnWidth() {},
  };
}

function loadOrderPackingGas(sheets) {
  const gs = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');
  const ss = {
    getId: () => 'TEST_SS_1234567890123456',
    getName: () => 'P26 Test',
    getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh',
    getSheetByName: (n) => sheets[n] || null,
    getSheets: () => Object.values(sheets),
    insertSheet: (n) => (sheets[n] = createSimpleMockSheet(n, [])),
  };
  const sandbox = {
    console, Date, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error,
    parseInt, parseFloat, isNaN,
    Logger: { log() {} },
    Utilities: {
      formatDate(d) {
        if (!(d instanceof Date) || isNaN(d.getTime())) return String(d || '');
        const p = (n) => String(n).padStart(2, '0');
        return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
      },
      base64EncodeWebSafe: (s) => Buffer.from(String(s)).toString('base64url'),
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({ getContent: () => txt, setMimeType() { return this; } }),
    },
    SpreadsheetApp: {
      openById: () => ss,
      getActiveSpreadsheet: () => ss,
      flush: () => {},
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(gs, sandbox);
  sandbox.verifyAdminJwt = () => ({ ok: true, user: { username: 'admin', role: 'admin' } });
  return sandbox;
}

test('PKK4 duplicate (SKU+DN) with distinct qty [174, 8, 10]: editing 8 -> 12 updates ONLY row 8 on Check sheet PK', () => {
  const planRows = [
    ['H1'], ['H2'],
    ['', '', '', new Date(2026, 6, 21, 12), '', '', '', 'GA10868-US', 174, 86760320, '', 'US', 'DGF', '', '', '', '', '', '', '', '', 'NCU'],
    ['', '', '', new Date(2026, 6, 21, 12), '', '', '', 'GA10868-US', 8, 86760320, '', 'US', 'DGF', '', '', '', '', '', '', '', '', 'NCU'],
    ['', '', '', new Date(2026, 6, 21, 12), '', '', '', 'GA10868-US', 10, 86760320, '', 'US', 'DGF', '', '', '', '', '', '', '', '', 'NCU'],
  ];
  const pkRows = [
    ['H1'], ['H2'], ['H3'], ['H4'],
    ['NO', 'Ngày', 'Model', 'Model+Des', 'GPN', 'Remark', 'Mã hàng', 'DN', 'Country', 'Fwd', 'K', 'L', 'M', 'N', 'SL'],
    [1, '', '', '', '', '', 'GA10868-US', 86760320, 'US', 'DGF', '', '', '', '', 174],
    [2, '', '', '', '', '', 'GA10868-US', 86760320, 'US', 'DGF', '', '', '', '', 8],
    [3, '', '', '', '', '', 'GA10868-US', 86760320, 'US', 'DGF', '', '', '', '', 10],
  ];
  const planSheet = createSimpleMockSheet('Plan ship', planRows);
  const pkSheet = createSimpleMockSheet('Check sheet PK', pkRows);
  const sb = loadOrderPackingGas({ 'Plan ship': planSheet, 'Check sheet PK': pkSheet });

  const out = JSON.parse(sb.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateOrderPackingRow',
        originalMatch: { rowNumber: 4, sku: 'GA10868-US', dn: '86760320', qty: 8, shipDate: '2026-07-21' },
        updatedRow: { shipDate: '2026-07-21', sku: 'GA10868-US', qty: 12, dn: '86760320', remark: '', country: 'US', forwarder: 'DGF', ncuCu: 'NCU' },
        pkRows: [{ sku: 'GA10868-US', dn: '86760320', palletQty: 12 }],
      }),
    },
  }).getContent());

  assert.equal(out.ok, true, JSON.stringify(out));
  assert.equal(out.data.pkResult.synced, true, JSON.stringify(out.data.pkResult));
  assert.equal(pkSheet._rows[5][14], 174, 'Sibling row 174 MUST stay untouched');
  assert.equal(pkSheet._rows[6][14], 12, 'Target row 8 MUST update to 12');
  assert.equal(pkSheet._rows[7][14], 10, 'Sibling row 10 MUST stay untouched');
});

test('4CS4 ambiguous duplicate (SKU+DN) with equal qty [10, 10]: safely skips PK sync without wiping sibling', () => {
  const planRows = [
    ['H1'], ['H2'],
    ['', '', '', new Date(2026, 6, 17, 12), '', '', '', 'GA11581-US', 10, 86764017, '', 'US', 'DGF', '', '', '', '', '', '', '', '', 'NCU'],
    ['', '', '', new Date(2026, 6, 17, 12), '', '', '', 'GA11581-US', 10, 86764017, '', 'US', 'DGF', '', '', '', '', '', '', '', '', 'NCU'],
  ];
  const pkRows = [
    ['H1'], ['H2'], ['H3'], ['H4'],
    ['NO', 'Ngày', 'Model', 'Model+Des', 'GPN', 'Remark', 'Mã hàng', 'DN', 'Country', 'Fwd', 'K', 'L', 'M', 'N', 'SL'],
    [1, '', '', '', '', '', 'GA11581-US', 86764017, 'US', 'DGF', '', '', '', '', 10],
    [2, '', '', '', '', '', 'GA11581-US', 86764017, 'US', 'DGF', '', '', '', '', 10],
  ];
  const planSheet = createSimpleMockSheet('Plan ship', planRows);
  const pkSheet = createSimpleMockSheet('Check sheet PK', pkRows);
  const sb = loadOrderPackingGas({ 'Plan ship': planSheet, 'Check sheet PK': pkSheet });

  const out = JSON.parse(sb.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateOrderPackingRow',
        originalMatch: { rowNumber: 3, sku: 'GA11581-US', dn: '86764017', qty: 10, shipDate: '2026-07-17' },
        updatedRow: { shipDate: '2026-07-17', sku: 'GA11581-US', qty: 15, dn: '86764017', remark: '', country: 'US', forwarder: 'DGF', ncuCu: 'NCU' },
        pkRows: [{ sku: 'GA11581-US', dn: '86764017', palletQty: 15 }],
      }),
    },
  }).getContent());

  assert.equal(out.ok, true, JSON.stringify(out));
  assert.equal(planSheet._rows[2][8], 15, 'Plan ship row 3 updated safely');
  assert.equal(planSheet._rows[3][8], 10, 'Plan ship sibling row 4 untouched');
  assert.equal(out.data.pkResult.synced, false);
  assert.equal(out.data.pkResult.reason, 'AMBIGUOUS_DUPLICATE_SKU_DN');
  assert.equal(out.data.pkResult.duplicateCount, 2);
  assert.equal(pkSheet._rows[5][14], 10, 'PK row 1 must NOT be wiped');
  assert.equal(pkSheet._rows[6][14], 10, 'PK row 2 must NOT be wiped');
});

test('inferNotificationType classifies AMBIGUOUS_DUPLICATE_SKU_DN toast as warning', () => {
  const msg = 'Đã cập nhật dòng 3 trên Google Sheets · Lưu ý: Check sheet PK chưa tự đồng bộ vì có 2 dòng trùng SKU + DN (đã bảo vệ dòng anh em).!';
  assert.equal(inferNotificationType(msg), 'warning');
});
