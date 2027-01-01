import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const GAS_SOURCE = fs.readFileSync(
  new URL('../apps-script/OrderPacking.gs', import.meta.url),
  'utf8',
);

function colToLetter(col) {
  let n = col;
  let out = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function createStats() {
  return {
    openById: 0,
    openByIdCalls: [],
    getValue: 0,
    getValues: 0,
    setValue: 0,
    setValues: 0,
    setValuesRanges: [],
    getFormulas: 0,
    setNumberFormat: 0,
    cacheGet: 0,
    cachePut: 0,
    cacheRemove: 0,
  };
}

function createMockCache(stats, options = {}) {
  const store = new Map();
  return {
    _store: store,
    get(key) {
      stats.cacheGet += 1;
      if (options.throwOnGet) throw new Error('CACHE_GET_ERROR');
      return store.has(key) ? store.get(key) : null;
    },
    put(key, val, ttl) {
      stats.cachePut += 1;
      if (options.throwOnPut) throw new Error('CACHE_QUOTA_EXCEEDED');
      if (val && String(val).length > 100000) {
        throw new Error('Argument too large: value');
      }
      store.set(key, String(val));
      if (options.onPut) options.onPut(key, val, ttl);
    },
    remove(key) {
      stats.cacheRemove += 1;
      if (options.throwOnRemove) throw new Error('CACHE_REMOVE_ERROR');
      store.delete(key);
    },
  };
}

function createMockSheet(name, initialRows = [], initialFormulas = [], stats = createStats(), options = {}) {
  const rows = initialRows.map((r) => [...r]);
  const formulas = initialFormulas.map((r) => [...r]);
  const formats = [];

  const ensureCell = (r, c) => {
    while (rows.length < r) rows.push([]);
    while (rows[r - 1].length < c) rows[r - 1].push('');
    while (formulas.length < r) formulas.push([]);
    while (formulas[r - 1].length < c) formulas[r - 1].push('');
  };

  const makeRange = (row, col, numRows = 1, numCols = 1) => {
    const rangeObj = {
      getValue() {
        stats.getValue += 1;
        ensureCell(row, col);
        return rows[row - 1][col - 1];
      },
      getValues() {
        stats.getValues += 1;
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            ensureCell(row + r, col + c);
            line.push(rows[row + r - 1][col + c - 1]);
          }
          out.push(line);
        }
        return out;
      },
      getDisplayValues() {
        return this.getValues().map((line) =>
          line.map((v) => (v == null ? '' : String(v))),
        );
      },
      setValue(val) {
        stats.setValue += 1;
        ensureCell(row, col);
        rows[row - 1][col - 1] = val;
        if (typeof val === 'string' && val.startsWith('=')) {
          formulas[row - 1][col - 1] = val;
        } else {
          formulas[row - 1][col - 1] = '';
        }
        return rangeObj;
      },
      setValues(vals) {
        stats.setValues += 1;
        stats.setValuesRanges.push({
          sheet: name,
          row,
          col,
          numRows: vals.length,
          numCols: vals[0] ? vals[0].length : 0,
          a1: `${colToLetter(col)}${row}:${colToLetter(col + (vals[0]?.length || 1) - 1)}${row + vals.length - 1}`,
        });
        for (let r = 0; r < vals.length; r++) {
          for (let c = 0; c < vals[r].length; c++) {
            ensureCell(row + r, col + c);
            rows[row + r - 1][col + c - 1] = vals[r][c];
            if (typeof vals[r][c] === 'string' && vals[r][c].startsWith('=')) {
              formulas[row + r - 1][col + c - 1] = vals[r][c];
            } else {
              formulas[row + r - 1][col + c - 1] = '';
            }
          }
        }
        return rangeObj;
      },
      setFormulaR1C1(f) {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            ensureCell(row + r, col + c);
            formulas[row + r - 1][col + c - 1] = f;
          }
        }
        return rangeObj;
      },
      getFormulasR1C1() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            ensureCell(row + r, col + c);
            line.push(formulas[row + r - 1][col + c - 1] || '');
          }
          out.push(line);
        }
        return out;
      },
      setFontWeight() { return rangeObj; },
      setNumberFormat(fmt) {
        stats.setNumberFormat += 1;
        formats.push({ row, col, fmt });
        return rangeObj;
      },
      setBackground() { return rangeObj; },
      setHorizontalAlignment() { return rangeObj; },
      setVerticalAlignment() { return rangeObj; },
      setWrap() { return rangeObj; },
      setBorder() { return rangeObj; },
      copyTo(target) {
        const srcVals = this.getValues();
        target.setValues(srcVals);
      },
    };
    if (!options.omitGetFormulas) {
      rangeObj.getFormulas = () => {
        stats.getFormulas += 1;
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            ensureCell(row + r, col + c);
            line.push(formulas[row + r - 1][col + c - 1] || '');
          }
          out.push(line);
        }
        return out;
      };
    }
    return rangeObj;
  };

  return {
    _rows: rows,
    _formulas: formulas,
    _formats: formats,
    getName: () => name,
    getLastRow: () => rows.length,
    getLastColumn: () => rows.reduce((m, r) => Math.max(m, r.length), 0),
    getMaxRows: () => Math.max(rows.length + 20, 50),
    getMaxColumns: () => 30,
    getRange: makeRange,
    setFrozenRows() {},
    setColumnWidth() {},
    deleteRow(rowNum) {
      rows.splice(rowNum - 1, 1);
      formulas.splice(rowNum - 1, 1);
    },
    insertRowsAfter(afterRow, count) {
      for (let i = 0; i < count; i++) {
        rows.splice(afterRow, 0, []);
        formulas.splice(afterRow, 0, []);
      }
    },
    deleteRows(startRow, count) {
      rows.splice(startRow - 1, count);
      formulas.splice(startRow - 1, count);
    },
  };
}

function createMockSpreadsheet(id, name, sheetsMap = {}, stats = createStats()) {
  const sheets = new Map(Object.entries(sheetsMap));
  return {
    _sheets: sheets,
    getId: () => id,
    getName: () => name,
    getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh',
    getSheetByName: (n) => sheets.get(n) || null,
    getSheets: () => Array.from(sheets.values()),
    insertSheet: (n) => {
      const sh = createMockSheet(n, [], [], stats);
      sheets.set(n, sh);
      return sh;
    },
  };
}

function loadGasSandbox({
  spreadsheets = {},
  activeId = '',
  properties = {},
  stats = createStats(),
  cache = undefined,
  disableCacheService = false,
} = {}) {
  const props = { ...properties };
  const ssMap = new Map(Object.entries(spreadsheets));

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    parseInt,
    parseFloat,
    isNaN,
    Logger: { log() {} },
    Utilities: {
      formatDate(d, _tz, fmt) {
        if (!(d instanceof Date) || isNaN(d.getTime())) return String(d || '');
        const pad = (n) => String(n).padStart(2, '0');
        const y = d.getFullYear();
        const m = pad(d.getMonth() + 1);
        const day = pad(d.getDate());
        if (fmt === 'yyyy-MM-dd') return `${y}-${m}-${day}`;
        return `${y}-${m}-${day}`;
      },
      base64EncodeWebSafe(s) {
        return Buffer.from(String(s)).toString('base64url');
      },
      computeHmacSha256Signature(data, secret) {
        return Array.from(
          Buffer.from(`${data}.${secret}`),
        );
      },
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = String(v); },
      }),
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {},
      }),
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({
        _text: txt,
        getContent: () => txt,
        setMimeType() { return this; },
      }),
    },
    SpreadsheetApp: {
      openById: (id) => {
        stats.openById += 1;
        stats.openByIdCalls.push(id);
        const ss = ssMap.get(id);
        if (!ss) throw new Error(`Spreadsheet not found: ${id}`);
        return ss;
      },
      getActiveSpreadsheet: () => (activeId ? ssMap.get(activeId) || null : null),
      flush: () => {},
    },
  };

  if (!disableCacheService) {
    sandbox.CacheService = {
      getScriptCache: () => (cache !== undefined ? cache : createMockCache(stats)),
    };
  }

  vm.createContext(sandbox);
  vm.runInContext(GAS_SOURCE, sandbox);
  return { sandbox, stats };
}

function makeStandardA1Rows() {
  return [
    ['TITLE ROW'],
    ['TT', 'Model', 'SKU', 'CT', 'Box/layer', 'Layer/pallet', 'Box/PL', "Q'ty/pallet", 'Box size', '', 'Pallet size', 'Thùng trống', 'Nắp', 'Quây', 'Nẹp góc trên 2', 'Nẹp góc trên 2', 'Nẹp góc cạnh 4'],
    [1, 'CGY4', 'SKU-001', 10, 4, 3, 12, 120, '10x10', '', '1200x1000', 'EB1', 'L1', 'S1', 'CT1', 'CT2', 'CS1'],
    [2, 'CGY4', 'SKU-002', 20, 5, 4, 20, 400, '20x20', '', '1200x1000', 'EB2', 'L2', 'S2', 'CT1B', 'CT2B', 'CS1B'],
  ];
}

function makeStandardA1Formulas() {
  return [
    [],
    [],
    ['', '', '', '', '', '', '=E3*F3', '=G3*D3', '', '', '', '', '', '', '', '', ''],
    ['', '', '', '', '', '', '=E4*F4', '=G4*D4', '', '', '', '', '', '', '', '', ''],
  ];
}

// =========================================================================
// 1. buildContiguousColSegments unit tests
// =========================================================================
test('buildContiguousColSegments: empty, single, contiguous, unsorted & gapped columns', () => {
  const { sandbox } = loadGasSandbox();
  const toPlain = (v) => JSON.parse(JSON.stringify(v));

  assert.deepEqual(toPlain(sandbox.buildContiguousColSegments({})), []);
  assert.deepEqual(toPlain(sandbox.buildContiguousColSegments({ 5: 'x', 0: 'bad', '-2': 'bad' })), [
    { startCol: 5, endCol: 5, values: ['x'] },
  ]);
  // Standard Plan ship input cols: D (4), H..M (8..13), V (22) -> exactly 3 contiguous segments
  const planSegs = toPlain(sandbox.buildContiguousColSegments({
    22: 'CU',
    10: 86801,
    4: '2027-01-05',
    8: 'SKU-A',
    13: 'DHL',
    9: 200,
    12: 'US',
    11: 'ok',
  }));
  assert.deepEqual(planSegs, [
    { startCol: 4, endCol: 4, values: ['2027-01-05'] },
    { startCol: 8, endCol: 13, values: ['SKU-A', 200, 86801, 'ok', 'US', 'DHL'] },
    { startCol: 22, endCol: 22, values: ['CU'] },
  ]);
});

// =========================================================================
// 2. readA1RowSnapshot RPC count (13 -> 1)
// =========================================================================
test('readA1RowSnapshot reads entire A1 row in 1 getValues call (0 getValue calls)', () => {
  const stats = createStats();
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), makeStandardA1Formulas(), stats);
  const { sandbox } = loadGasSandbox({ stats });

  const layout = sandbox.getA1Layout(a1Sheet);
  // Reset stats after header layout detection
  stats.getValue = 0;
  stats.getValues = 0;

  const snap = JSON.parse(JSON.stringify(sandbox.readA1RowSnapshot(a1Sheet, layout, 3)));
  assert.equal(stats.getValues, 1);
  assert.equal(stats.getValue, 0);
  assert.equal(snap.model, 'CGY4');
  assert.equal(snap.sku, 'SKU-001');
  assert.equal(snap.ct, 10);
  assert.equal(snap.boxPerLayer, 4);
  assert.equal(snap.layerPerPallet, 3);
  assert.equal(snap.boxSize, '10x10');
  assert.equal(snap.palletSize, '1200x1000');
  assert.equal(snap.emptyBoxDim, 'EB1');
  assert.equal(snap.lidDim, 'L1');
  assert.equal(snap.sleeveDim, 'S1');
  assert.equal(snap.cornerTop1Dim, 'CT1');
  assert.equal(snap.cornerTop2Dim, 'CT2');
  assert.equal(snap.cornerSideDim, 'CS1');
});

test('readA1RowSnapshot handles missing optional columns gracefully', () => {
  const stats = createStats();
  const rows = [
    ['TT', 'Model', 'SKU', 'CT', 'Box/layer', 'Layer/pallet', 'Box/PL', "Q'ty/pallet"],
    [1, 'PKK4', 'GA123', 15, 6, 2, 12, 180],
  ];
  const a1Sheet = createMockSheet('A1', rows, [], stats);
  const { sandbox } = loadGasSandbox({ stats });
  const layout = sandbox.getA1Layout(a1Sheet);
  stats.getValue = 0;
  stats.getValues = 0;

  const snap = JSON.parse(JSON.stringify(sandbox.readA1RowSnapshot(a1Sheet, layout, 2)));
  assert.equal(stats.getValues, 1);
  assert.equal(stats.getValue, 0);
  assert.equal(snap.sku, 'GA123');
  assert.equal(snap.ct, 15);
  assert.equal(snap.boxSize, '');
  assert.equal(snap.cornerSideDim, '');
});

// =========================================================================
// 3. upsertA1RowOnSheet batching & formula preservation
// =========================================================================
test('upsertA1RowOnSheet (update) batches writes and preserves Box/PL & Q\'ty/pallet formulas', () => {
  const stats = createStats();
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), makeStandardA1Formulas(), stats);
  const { sandbox } = loadGasSandbox({ stats });

  const res = JSON.parse(JSON.stringify(sandbox.upsertA1RowOnSheet(
    a1Sheet,
    'update',
    {
      sku: 'SKU-001',
      expected: {
        model: 'CGY4',
        sku: 'SKU-001',
        ct: 10,
        boxPerLayer: 4,
        layerPerPallet: 3,
      },
    },
    {
      model: 'CGY4',
      sku: 'SKU-001',
      ct: 12,
      boxPerLayer: 5,
      layerPerPallet: 4,
      boxSize: '15x15',
      palletSize: '1100x1100',
      emptyBoxDim: 'EB-NEW',
      lidDim: 'L-NEW',
      sleeveDim: 'S-NEW',
      cornerTop1Dim: 'CT1N',
      cornerTop2Dim: 'CT2N',
      cornerSideDim: 'CS1N',
    },
  )));

  assert.equal(res.ok, true);
  assert.equal(stats.setValue, 0, 'Should NOT use individual setValue RPCs for A1 update');
  assert.equal(stats.setValues, 3, 'Should batch into B:F, I:I, K:Q leaving G:H formulas and J untouched');
  assert.equal(a1Sheet._formulas[2][6], '=E3*F3', 'Box/PL formula must remain intact');
  assert.equal(a1Sheet._formulas[2][7], '=G3*D3', 'Q\'ty/pallet formula must remain intact');
  assert.equal(a1Sheet._rows[2][3], 12);
  assert.equal(a1Sheet._rows[2][4], 5);
  assert.equal(a1Sheet._rows[2][5], 4);
  assert.equal(a1Sheet._rows[2][8], '15x15');
  assert.equal(a1Sheet._rows[2][10], '1100x1100');
  assert.equal(a1Sheet._rows[2][16], 'CS1N');
});

test('upsertA1RowOnSheet (update) computes missing formula cell without touching sibling formula', () => {
  const stats = createStats();
  const formulas = makeStandardA1Formulas();
  formulas[2][7] = ''; // Remove Q'ty/pallet formula ONLY on row 3
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), formulas, stats);
  const { sandbox } = loadGasSandbox({ stats });

  const res = JSON.parse(JSON.stringify(sandbox.upsertA1RowOnSheet(
    a1Sheet,
    'update',
    { sku: 'SKU-001' },
    { model: 'CGY4', sku: 'SKU-001', ct: 10, boxPerLayer: 6, layerPerPallet: 3, palletSize: '1200x1000' },
  )));

  assert.equal(res.ok, true);
  assert.equal(a1Sheet._formulas[2][6], '=E3*F3', 'Box/PL formula must stay intact');
  assert.equal(a1Sheet._rows[2][7], 180, 'Q\'ty/pallet should be computed (6 * 3 * 10 = 180)');
  assert.equal(stats.setValue, 0);
});

test('upsertA1RowOnSheet (update) merges B:I into 1 batch when neither Box/PL nor Q\'ty/pallet has formulas', () => {
  const stats = createStats();
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), [], stats);
  const { sandbox } = loadGasSandbox({ stats });

  const res = JSON.parse(JSON.stringify(sandbox.upsertA1RowOnSheet(
    a1Sheet,
    'update',
    { sku: 'SKU-001' },
    { model: 'CGY4', sku: 'SKU-001', ct: 10, boxPerLayer: 8, layerPerPallet: 4, boxSize: '12x12', palletSize: '1200x1000' },
  )));

  assert.equal(res.ok, true);
  assert.equal(stats.setValues, 2, 'B:I (inputs + G,H computed) and K:Q = only 2 setValues calls!');
  assert.equal(a1Sheet._rows[2][6], 32);
  assert.equal(a1Sheet._rows[2][7], 320);
  assert.equal(stats.setValue, 0);
});

test('upsertA1RowOnSheet (update) detects ROW_CONFLICT via batched snapshot', () => {
  const stats = createStats();
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), makeStandardA1Formulas(), stats);
  const { sandbox } = loadGasSandbox({ stats });

  const res = JSON.parse(JSON.stringify(sandbox.upsertA1RowOnSheet(
    a1Sheet,
    'update',
    { sku: 'SKU-001', expected: { ct: 999 } },
    { model: 'CGY4', sku: 'SKU-001', ct: 12, boxPerLayer: 4, layerPerPallet: 3 },
  )));

  assert.equal(res.ok, false);
  assert.equal(res.error, 'ROW_CONFLICT');
  assert.equal(res.conflict.diffs[0].field, 'ct');
  assert.equal(stats.getValue, 0);
});

test('upsertA1RowOnSheet (create) appends cleanly, handles mock without getFormulas', () => {
  const stats = createStats();
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), [], stats, { omitGetFormulas: true });
  const { sandbox } = loadGasSandbox({ stats });

  // Override ensureFormulasInRanges noop if sheet omits getFormulas
  sandbox.ensureFormulasInRanges = () => {};
  const res = JSON.parse(JSON.stringify(sandbox.upsertA1RowOnSheet(
    a1Sheet,
    'create',
    null,
    { model: 'CGY4', sku: 'SKU-NEW', ct: 25, boxPerLayer: 4, layerPerPallet: 2, palletSize: '1200x1000' },
  )));

  assert.equal(res.ok, true);
  assert.equal(res.rowNumber, 5);
  assert.equal(a1Sheet._rows[4][2], 'SKU-NEW');
  assert.equal(a1Sheet._rows[4][6], 8);
  assert.equal(a1Sheet._rows[4][7], 200);
});

// =========================================================================
// 4. Plan ship updateOrderPackingRow batching & formula column safety
// =========================================================================
test('updateOrderPackingRow reads row once and writes 3 contiguous segments (protects formula cols)', () => {
  const stats = createStats();
  const planRows = [
    ['HEADER 1'],
    ['Key SKU', 'Week', 'Ship date', 'Model', 'Model+Des', 'SKU', 'Q\'ty', 'DN', 'REMARK', 'Country', 'Fowarder'],
    // Row 3 (col index 0-based):
    // A(1)=formula, B(2)=formula, C(3)=formula, D(4)=shipDate, E(5)=formula, F(6)=formula, G(7)=formula,
    // H(8)=sku, I(9)=qty, J(10)=dn, K(11)=remark, L(12)=country, M(13)=forwarder, N..U(14..21)=formulas, V(22)=ncuCu
    ['KEY-F', 'W42', 'W42', new Date(2027, 0, 5, 12, 0, 0), 'M-F', 'MD-F', 'F-7', 'SKU-001', 200, 86801234, 'note gốc', 'US', 'DHL', 'F14', 'F15', 'F16', 'F17', 'F18', 'F19', 'F20', 'F21', 'CU'],
  ];
  const planFormulas = [
    [],
    [],
    ['=H3&J3', '=WEEKNUM(D3,2)', '=D3', '', '=A3', '=B3', '=C3', '', '', '', '', '', '', '=I3*1', '=I3*2', '=I3*3', '=I3*4', '=I3*5', '=I3*6', '=I3*7', '=I3*8', ''],
  ];
  const planSheet = createMockSheet('Plan ship', planRows, planFormulas, stats);
  const a1Sheet = createMockSheet('A1', makeStandardA1Rows(), makeStandardA1Formulas(), stats);
  const ss = createMockSpreadsheet('SHEET_PLAN_1', 'P26 CGY4', {
    'Plan ship': planSheet,
    A1: a1Sheet,
  }, stats);

  const { sandbox } = loadGasSandbox({
    spreadsheets: { SHEET_PLAN_1: ss },
    activeId: 'SHEET_PLAN_1',
    properties: { SPREADSHEET_ID: 'SHEET_PLAN_1', REGISTRY_SPREADSHEET_ID: 'SHEET_PLAN_1' },
    stats,
  });

  // Bypass JWT check for backend batching verification
  sandbox.verifyAdminJwt = () => ({ ok: true, user: { username: 'admin', role: 'admin' } });

  stats.getValue = 0;
  stats.setValue = 0;
  stats.setValues = 0;
  stats.setValuesRanges = [];
  stats.setNumberFormat = 0;

  const out = JSON.parse(sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateOrderPackingRow',
        spreadsheetId: 'SHEET_PLAN_1',
        originalMatch: { rowNumber: 3, dn: '86801234', sku: 'SKU-001', shipDate: '2027-01-05', qty: 200 },
        updatedRow: {
          shipDate: '2027-01-05', // unchanged date -> skip setNumberFormat RPC!
          sku: 'SKU-001',
          qty: 250,
          dn: '86801234',
          remark: 'note gốc',
          country: 'US',
          forwarder: 'DHL',
          ncuCu: 'CU',
        },
      }),
    },
  }).getContent());

  assert.equal(out.ok, true, JSON.stringify(out));
  assert.equal(stats.getValue, 0, 'Plan ship current row must be read with 1 getValues call, 0 getValue calls');
  assert.equal(stats.setValue, 0, 'Plan ship inputs must be written with setValues, 0 setValue calls');
  assert.deepEqual(
    stats.setValuesRanges.filter((r) => r.sheet === 'Plan ship').map((r) => r.a1),
    ['D3:D3', 'H3:M3', 'V3:V3'],
    'Should write exactly 3 contiguous segments (D3, H3:M3, V3) leaving formula columns untouched',
  );
  assert.equal(stats.setNumberFormat, 0, 'Unchanged shipDate should skip extra setNumberFormat RPC');
  assert.equal(planSheet._formulas[2][0], '=H3&J3');
  assert.equal(planSheet._formulas[2][4], '=A3');
  assert.equal(planSheet._formulas[2][13], '=I3*1');
  assert.equal(planSheet._rows[2][8], 250);
  assert.match(String(planSheet._rows[2][10]), /note gốc/);
  assert.match(String(planSheet._rows[2][10]), /200\s*(?:→|->)\s*250|SL/i);

  // When shipDate DOES change, setNumberFormat MUST be called
  stats.setNumberFormat = 0;
  const out2 = JSON.parse(sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateOrderPackingRow',
        spreadsheetId: 'SHEET_PLAN_1',
        originalMatch: { rowNumber: 3, dn: '86801234', sku: 'SKU-001', shipDate: '2027-01-05', qty: 250 },
        updatedRow: {
          shipDate: '2027-01-08',
          sku: 'SKU-001',
          qty: 250,
          dn: '86801234',
          remark: '',
          country: 'US',
          forwarder: 'DHL',
          ncuCu: 'CU',
        },
      }),
    },
  }).getContent());
  assert.equal(out2.ok, true, JSON.stringify(out2));
  assert.equal(stats.setNumberFormat, 1, 'Changed shipDate must apply mm/dd/yyyy number format');
  assert.match(String(planSheet._rows[2][10]), /2027-01-05|2027-01-08|Ngày|Date/i, 'Changed shipDate should be noted in remark');

  // When ONLY remark is cleared (no other field changes), cell must become exact empty string
  const out3 = JSON.parse(sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateOrderPackingRow',
        spreadsheetId: 'SHEET_PLAN_1',
        originalMatch: { rowNumber: 3, dn: '86801234', sku: 'SKU-001', shipDate: '2027-01-08', qty: 250 },
        updatedRow: {
          shipDate: '2027-01-08',
          sku: 'SKU-001',
          qty: 250,
          dn: '86801234',
          remark: '',
          country: 'US',
          forwarder: 'DHL',
          ncuCu: 'CU',
        },
      }),
    },
  }).getContent());
  assert.equal(out3.ok, true, JSON.stringify(out3));
  assert.equal(planSheet._rows[2][10], '', 'Clearing remark without changing other fields must clear cell');
});

// =========================================================================
// 5. CacheService behavior (hit/miss, invalidation, isolation, fault-tolerance)
// =========================================================================
test('CacheService caches _Models reads (cold=1 sheet read, warm=0) and invalidates on upsert & status change', () => {
  const stats = createStats();
  const cache = createMockCache(stats);
  const modelsSheet = createMockSheet('_Models', [
    ['modelKey', 'project', 'modelName', 'spreadsheetId', 'a1SheetName', 'planSheetName', 'pkSheetName', 'status', 'color', 'updatedAt'],
    ['P26_CGY4', 'P26', 'CGY4', '1z9rUPPxxTSP9QO-9Y2MjENIPhev0V0_WUIrj_RKe3vo', 'A1', 'Plan ship', 'Check sheet PK', 'active', '#6366f1', '2027-01-01T00:00:00Z'],
  ], [], stats);
  const regSs = createMockSpreadsheet('REG_SS_ID_12345678901234', 'CENTRAL', { _Models: modelsSheet }, stats);
  const { sandbox } = loadGasSandbox({ spreadsheets: { [regSs.getId()]: regSs }, stats, cache });

  // Cold read
  const m1 = JSON.parse(JSON.stringify(sandbox.readModelsFromRegistry(regSs)));
  assert.equal(m1.length, 1);
  assert.equal(stats.getValues, 1);
  assert.equal(stats.cachePut, 1);

  // Warm read -> 0 sheet reads!
  const m2 = JSON.parse(JSON.stringify(sandbox.readModelsFromRegistry(regSs)));
  assert.equal(m2.length, 1);
  assert.equal(stats.getValues, 1, 'Warm read must hit CacheService with 0 sheet reads');

  // Upsert new model -> immediately invalidates cache!
  const addRes = JSON.parse(JSON.stringify(sandbox.upsertModelInRegistry(regSs, {
    mode: 'create',
    project: 'P26',
    modelName: '4CS4',
    spreadsheetId: '1u5R5cFHs7-152sm4JIfEuxfu8KauKPhI-YXFelgc123',
  })));
  assert.equal(addRes.ok, true);
  assert.equal(addRes.models.length, 2, 'Response after upsert must reflect fresh DB immediately');
  assert.ok(stats.cacheRemove >= 1);

  // setModelStatus -> immediately invalidates cache!
  const archRes = JSON.parse(JSON.stringify(sandbox.setModelStatusInRegistry(regSs, 'P26_4CS4', 'archived')));
  assert.equal(archRes.ok, true);
  const archived = archRes.models.find((x) => x.modelKey === 'P26_4CS4');
  assert.equal(archived.status, 'archived');
});

test('CacheService caches _AppConfig map per spreadsheetId (1 cold read for both model & default keys, isolated across files)', () => {
  const stats = createStats();
  const cache = createMockCache(stats);
  const centralCfg = createMockSheet('_AppConfig', [
    ['key', 'value', 'updatedAt', 'note'],
    ['orderPackingColumnMapping:default', JSON.stringify({ planDest: { shipDate: 'E' } }), '2027-01-01T00:00:00Z', 'default'],
  ], [], stats);
  const legacyCfg = createMockSheet('_AppConfig', [
    ['key', 'value', 'updatedAt', 'note'],
    ['orderPackingColumnMapping', JSON.stringify({ planDest: { shipDate: 'F' } }), '2027-01-01T00:00:00Z', 'legacy'],
  ], [], stats);

  const centralSs = createMockSpreadsheet('CENTRAL_DB_ID_1234567890', 'SHIPPING[G]', { _AppConfig: centralCfg }, stats);
  const modelSs = createMockSpreadsheet('MODEL_DB_ID_987654321000', 'P26 CGY4', { _AppConfig: legacyCfg }, stats);
  const { sandbox } = loadGasSandbox({
    spreadsheets: { [centralSs.getId()]: centralSs, [modelSs.getId()]: modelSs },
    stats,
    cache,
  });

  // Cold read for model without override: previously read _AppConfig TWICE (modelKey then default), now ONCE!
  const r1 = JSON.parse(JSON.stringify(sandbox.readColumnMappingFromSheet(modelSs, 'P26_4CS4', centralSs)));
  assert.equal(r1.mapping.planDest.shipDate, 'E');
  assert.equal(r1.scope, 'default');
  assert.equal(stats.getValues, 1, 'Cold miss must read _AppConfig only ONCE even when checking modelKey + default');

  // Warm read -> 0 sheet reads!
  const r2 = JSON.parse(JSON.stringify(sandbox.readColumnMappingFromSheet(modelSs, 'P26_4CS4', centralSs)));
  assert.equal(r2.mapping.planDest.shipDate, 'E');
  assert.equal(stats.getValues, 1);

  // Reading legacy modelSs without centralSs MUST NOT collide with centralSs cache
  const rLegacy = JSON.parse(JSON.stringify(sandbox.readColumnMappingFromSheet(modelSs, 'P26_CGY4', null)));
  assert.equal(rLegacy.mapping.planDest.shipDate, 'F');
  assert.equal(stats.getValues, 2, 'Separate spreadsheetId must have its own cache key');

  // saveColumnMappingToSheet immediately invalidates centralSs cache
  sandbox.saveColumnMappingToSheet(modelSs, { planDest: { shipDate: 'G' } }, 'P26_4CS4', centralSs);
  const r3 = JSON.parse(JSON.stringify(sandbox.readColumnMappingFromSheet(modelSs, 'P26_4CS4', centralSs)));
  assert.equal(r3.mapping.planDest.shipDate, 'G');
  assert.equal(r3.scope, 'model');
});

test('CacheService resilience: corrupt JSON, thrown exceptions, undefined CacheService, oversized payload', () => {
  const stats = createStats();
  const modelsSheet = createMockSheet('_Models', [
    ['modelKey', 'project', 'modelName', 'spreadsheetId', 'a1SheetName', 'planSheetName', 'pkSheetName', 'status', 'color', 'updatedAt'],
    ['P26_CGY4', 'P26', 'CGY4', '1z9rUPPxxTSP9QO-9Y2MjENIPhev0V0_WUIrj_RKe3vo', 'A1', 'Plan ship', 'Check sheet PK', 'active', '#6366f1', ''],
  ], [], stats);
  const regSs = createMockSpreadsheet('REG_RESILIENCE_1234567890', 'CENTRAL', { _Models: modelsSheet }, stats);

  // 1) Corrupt JSON in cache falls back to Google Sheets
  const corruptCache = createMockCache(stats);
  corruptCache._store.set('op_models_v1_' + regSs.getId(), '{broken-json');
  const sb1 = loadGasSandbox({ stats, cache: corruptCache }).sandbox;
  const list1 = JSON.parse(JSON.stringify(sb1.readModelsFromRegistry(regSs)));
  assert.equal(list1.length, 1);
  assert.equal(list1[0].modelKey, 'P26_CGY4');

  // 2) Cache throwing errors degrades cleanly
  const throwingCache = createMockCache(stats, { throwOnGet: true, throwOnPut: true, throwOnRemove: true });
  const sb2 = loadGasSandbox({ stats, cache: throwingCache }).sandbox;
  const addRes = JSON.parse(JSON.stringify(sb2.upsertModelInRegistry(regSs, {
    mode: 'create',
    project: 'P27',
    modelName: 'ABC4',
    spreadsheetId: '1ABCDEFGH123456789012345678901234',
  })));
  assert.equal(addRes.ok, true);

  // 3) CacheService completely undefined degrades cleanly
  const sb3 = loadGasSandbox({ stats, disableCacheService: true }).sandbox;
  const list3 = JSON.parse(JSON.stringify(sb3.readModelsFromRegistry(regSs)));
  assert.equal(list3.length, 2);

  // 4) Oversized payload (> 95KB) is skipped without throwing
  const putStats = createStats();
  const okCache = createMockCache(putStats);
  const sb4 = loadGasSandbox({ stats: putStats, cache: okCache }).sandbox;
  const bigOk = sb4.writeCacheJson('big_key', { pad: 'x'.repeat(96000) }, 300);
  assert.equal(bigOk, false);
  assert.equal(putStats.cachePut, 0);
});

test('readModelsFromRegistry does NOT cache fallback default when _Models sheet is missing', () => {
  const stats = createStats();
  const cache = createMockCache(stats);
  const emptySs = createMockSpreadsheet('EMPTY_REG_12345678901234', 'CENTRAL', {}, stats);
  const { sandbox } = loadGasSandbox({ stats, cache });

  const first = JSON.parse(JSON.stringify(sandbox.readModelsFromRegistry(emptySs)));
  assert.equal(first[0].isLegacyDefault, true);
  assert.equal(stats.cachePut, 0, 'Must NOT cache synthetic fallback default');
});

// =========================================================================
// 6. Per-request SpreadsheetApp.openById memoization
// =========================================================================
test('openRegistrySpreadsheet and openTargetSpreadsheet memoize openById per request', () => {
  const stats = createStats();
  const regId = '1REG_CENTRAL_ID_123456789012';
  const modelA = '1MODEL_A_ID_123456789012345';
  const modelB = '1MODEL_B_ID_123456789012345';

  const { sandbox } = loadGasSandbox({
    spreadsheets: {
      [regId]: createMockSpreadsheet(regId, 'CENTRAL', {}, stats),
      [modelA]: createMockSpreadsheet(modelA, 'CGY4', {}, stats),
      [modelB]: createMockSpreadsheet(modelB, 'PKK4', {}, stats),
    },
    properties: { REGISTRY_SPREADSHEET_ID: regId },
    stats,
  });

  sandbox.openRegistrySpreadsheet();
  sandbox.openRegistrySpreadsheet();
  sandbox.openTargetSpreadsheet(regId);
  sandbox.openTargetSpreadsheet(modelA);
  sandbox.openTargetSpreadsheet(modelA);
  sandbox.openTargetSpreadsheet(modelB);

  assert.equal(stats.openById, 3, 'Should call openById only ONCE per unique Spreadsheet ID');
  assert.deepEqual(stats.openByIdCalls, [regId, modelA, modelB]);

  sandbox.resetRuntimeCaches();
  sandbox.openRegistrySpreadsheet();
  assert.equal(stats.openById, 4, 'resetRuntimeCaches clears per-request memo');
});

// =========================================================================
// 7. migrateLegacyRegistryToCentralDb regression (never seeds central ID)
// =========================================================================
test('migrateLegacyRegistryToCentralDb creates empty _Models tab and preserves true P26_CGY4 spreadsheetId', () => {
  const stats = createStats();
  const legacyId = '1z9rUPPxxTSP9QO-9Y2MjENIPhev0V0_WUIrj_RKe3vo';
  const centralId = '1I3OYBoCzlDj0psW3RpUKKoytt7awykSef0A6djBI-QA';

  const legacyModels = createMockSheet('_Models', [
    ['modelKey', 'project', 'modelName', 'spreadsheetId', 'a1SheetName', 'planSheetName', 'pkSheetName', 'status', 'color', 'updatedAt'],
    ['P26_CGY4', 'P26', 'CGY4', legacyId, 'A1', 'Plan ship', 'Check sheet PK', 'active', '#6366f1', ''],
    ['P26_4CS4', 'P26', '4CS4', '1u5R5cFHs7-152sm4JIfEuxfu8KauKPhI-YXFelgc123', 'A1', 'Plan ship', 'Check sheet PK', 'active', '#0ea5e9', ''],
  ], [], stats);
  const legacyCfg = createMockSheet('_AppConfig', [
    ['key', 'value', 'updatedAt', 'note'],
    ['orderPackingColumnMapping', JSON.stringify({ planDest: { shipDate: 'D' } }), '2027-01-01T00:00:00Z', 'legacy'],
  ], [], stats);

  const legacySs = createMockSpreadsheet(legacyId, 'P26 CGY4 Order Packing', { _Models: legacyModels, _AppConfig: legacyCfg }, stats);
  const centralSs = createMockSpreadsheet(centralId, 'SHIPPING[G]', {}, stats);

  const { sandbox } = loadGasSandbox({
    spreadsheets: { [legacyId]: legacySs, [centralId]: centralSs },
    properties: { SPREADSHEET_ID: legacyId, REGISTRY_SPREADSHEET_ID: centralId },
    stats,
  });

  const res = JSON.parse(JSON.stringify(sandbox.migrateLegacyRegistryToCentralDb()));
  assert.equal(res.ok, true);
  assert.equal(res.migratedModels, 2);
  assert.equal(res.migratedMapping, true);

  const centralModels = JSON.parse(JSON.stringify(sandbox.readModelsFromRegistry(centralSs)));
  const cgy4 = centralModels.find((m) => m.modelKey === 'P26_CGY4');
  assert.ok(cgy4);
  assert.equal(cgy4.spreadsheetId, legacyId, 'P26_CGY4 MUST keep legacy sheet ID, NOT centralSs ID!');
  assert.notEqual(cgy4.spreadsheetId, centralId);

  // Idempotent on 2nd run
  const res2 = JSON.parse(JSON.stringify(sandbox.migrateLegacyRegistryToCentralDb()));
  assert.equal(res2.migratedModels, 0);
});
