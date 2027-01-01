import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import vm from 'node:vm';

const GAS_SOURCE = fs.readFileSync(
  new URL('../apps-script/OrderPacking.gs', import.meta.url),
  'utf8',
);

const TEST_SECRET = 'test-hs256-secret-only-for-unit-tests';

function signJwt(payload, secret = TEST_SECRET) {
  const header = Buffer.from(JSON.stringify({ alg: 'HS256', typ: 'JWT' })).toString('base64url');
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const input = `${header}.${body}`;
  const sig = crypto.createHmac('sha256', secret).update(input).digest('base64url');
  return `${input}.${sig}`;
}

function makeAdminToken(offsetSec = 600) {
  return signJwt({
    sub: 'V1584553',
    username: 'V1584553',
    role: 'admin',
    exp: Math.floor(Date.now() / 1000) + offsetSec,
  });
}

function makeUserToken(offsetSec = 600) {
  return signJwt({
    sub: 'OP001',
    username: 'OP001',
    role: 'user',
    exp: Math.floor(Date.now() / 1000) + offsetSec,
  });
}

function createMockSheet(name, initialRows = [], initialFormulas = []) {
  const rows = initialRows.map((r) => [...r]);
  const formulas = initialFormulas.map((r) => [...r]);
  const formats = [];

  const ensure = (r, c) => {
    while (rows.length < r) rows.push([]);
    while (rows[r - 1].length < c) rows[r - 1].push('');
    while (formulas.length < r) formulas.push([]);
    while (formulas[r - 1].length < c) formulas[r - 1].push('');
  };

  const makeRange = (row, col, numRows = 1, numCols = 1) => {
    const obj = {
      getValue() { ensure(row, col); return rows[row - 1][col - 1]; },
      getValues() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            ensure(row + r, col + c);
            line.push(rows[row + r - 1][col + c - 1]);
          }
          out.push(line);
        }
        return out;
      },
      getDisplayValues() {
        return this.getValues().map((l) => l.map((v) => (v == null ? '' : String(v))));
      },
      setValue(v) {
        ensure(row, col);
        rows[row - 1][col - 1] = v;
        formulas[row - 1][col - 1] = typeof v === 'string' && v.startsWith('=') ? v : '';
        return obj;
      },
      setValues(vals) {
        for (let r = 0; r < vals.length; r++) {
          for (let c = 0; c < vals[r].length; c++) {
            ensure(row + r, col + c);
            rows[row + r - 1][col + c - 1] = vals[r][c];
            formulas[row + r - 1][col + c - 1] =
              typeof vals[r][c] === 'string' && vals[r][c].startsWith('=') ? vals[r][c] : '';
          }
        }
        return obj;
      },
      getFormulas() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            ensure(row + r, col + c);
            line.push(formulas[row + r - 1][col + c - 1] || '');
          }
          out.push(line);
        }
        return out;
      },
      getFormulasR1C1() { return this.getFormulas(); },
      setFormulaR1C1(f) {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            ensure(row + r, col + c);
            formulas[row + r - 1][col + c - 1] = f;
          }
        }
        return obj;
      },
      setNumberFormat(fmt) { formats.push({ row, col, fmt }); return obj; },
      setNumberFormats() { return obj; },
      getBackground() { return '#ffffff'; },
      getBackgrounds() { return Array.from({ length: numRows }, () => Array(numCols).fill('#ffffff')); },
      setBackground() { return obj; },
      setBackgrounds() { return obj; },
      setFontWeight() { return obj; },
      setHorizontalAlignment() { return obj; },
      setVerticalAlignment() { return obj; },
      setWrap() { return obj; },
      setBorder() { return obj; },
      copyTo(target) {
        const srcF = this.getFormulas();
        const srcV = this.getValues();
        target.setValues(srcV.map((l, r) => l.map((v, c) => srcF[r]?.[c] || v)));
      },
    };
    return obj;
  };

  return {
    _rows: rows,
    _formulas: formulas,
    _formats: formats,
    getName: () => name,
    getLastRow: () => rows.length,
    getLastColumn: () => rows.reduce((m, r) => Math.max(m, r.length), 0),
    getMaxRows: () => Math.max(rows.length + 30, 60),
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

function createSpreadsheet(id, name, sheetsObj) {
  const sheets = new Map(Object.entries(sheetsObj));
  return {
    getId: () => id,
    getName: () => name,
    getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh',
    getSheetByName: (n) => sheets.get(n) || null,
    getSheets: () => Array.from(sheets.values()),
    insertSheet: (n) => {
      const sh = createMockSheet(n, [], []);
      sheets.set(n, sh);
      return sh;
    },
  };
}

function createEnv() {
  const a1Rows = [
    ['TITLE'],
    ['TT', 'Model', 'SKU', 'CT', 'Box/layer', 'Layer/pallet', 'Box/PL', "Q'ty/pallet", 'Box size', '', 'Pallet size', 'Thùng trống', 'Nắp', 'Quây', 'Nẹp góc trên 2', 'Nẹp góc trên 2', 'Nẹp góc cạnh 4'],
    [1, 'CGY4', 'SKU-FIRST', 10, 4, 3, 12, 120, '10x10', '', '1200x1000', '', '', '', '', '', ''],
    [2, 'CGY4', 'SKU-MID', 10, 5, 3, 15, 150, '12x12', '', '1200x1000', '', '', '', '', '', ''],
    [3, 'CGY4', 'SKU-LAST', 20, 6, 2, 12, 240, '14x14', '', '1200x1000', '', '', '', '', '', ''],
  ];
  const a1Formulas = [
    [], [],
    ['', '', '', '', '', '', '=E3*F3', '=G3*D3', '', '', '', '', '', '', '', '', ''],
    ['', '', '', '', '', '', '=E4*F4', '=G4*D4', '', '', '', '', '', '', '', '', ''],
    ['', '', '', '', '', '', '=E5*F5', '=G5*D5', '', '', '', '', '', '', '', '', ''],
  ];

  // Plan ship: Row 3 (FIRST), Row 4 (MIDDLE), Row 5 (LAST)
  const planRows = [
    ['H1'],
    ['Key SKU', 'Check', 'Week', 'Ship date', 'Model', 'Model+Des', 'SKU7', 'Mã hàng', "Q'ty", 'DN', 'REMARK', 'Country', 'Fowarder'],
    ['', '', '', new Date(2027, 0, 5, 12), '', '', '', 'SKU-FIRST', 100, 86800001, 'first note', 'US', 'DGF', '', '', '', '', '', '', '', '', 'CU'],
    ['', '', '', new Date(2027, 0, 6, 12), '', '', '', 'SKU-MID', 300, 86800002, 'mid note', 'UK', 'DSV', '', '', '', '', '', '', '', '', 'NCU'],
    ['', '', '', new Date(2027, 0, 7, 12), '', '', '', 'SKU-LAST', 200, 86800003, 'last note', 'CA', 'DHL Express', '', '', '', '', '', '', '', '', 'CU'],
  ];
  const planFormulas = [
    [], [],
    ['=H3', '=E3=H3', '=WEEKNUM(D3,2)', '', '=H3', '=H3', '=H3', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['=H4', '=E4=H4', '=WEEKNUM(D4,2)', '', '=H4', '=H4', '=H4', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['=H5', '=E5=H5', '=WEEKNUM(D5,2)', '', '=H5', '=H5', '=H5', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''],
  ];

  // Check sheet PK: Row 6 = FIRST (1 PL), Rows 7-8 = MIDDLE (2 PL), Row 9 = LAST (1 PL)
  const pkRows = [
    ['H1'], ['H2'], ['H3'], ['H4'],
    ['NO', 'Ngày', 'Model', 'Model+Des', 'GPN', 'Remark', 'Mã hàng', 'DN', 'Country', 'Fwd', 'K', 'L', 'M', 'N', 'SL'],
    [1, '2027-01-05', 'CGY4', '', '', '', 'SKU-FIRST', 86800001, 'US', 'DGF', '', '', '', '', 100],
    [2, '2027-01-06', 'CGY4', '', '', '', 'SKU-MID', 86800002, 'UK', 'DSV', '', '', '', '', 150],
    [3, '2027-01-06', 'CGY4', '', '', '', 'SKU-MID', 86800002, 'UK', 'DSV', '', '', '', '', 150],
    [4, '2027-01-07', 'CGY4', '', '', '', 'SKU-LAST', 86800003, 'CA', 'DHL Express', '', '', '', '', 200],
  ];

  const modelsSheet = createMockSheet('_Models', [
    ['modelKey', 'project', 'modelName', 'spreadsheetId', 'a1SheetName', 'planSheetName', 'pkSheetName', 'status', 'color', 'updatedAt'],
    ['P26_CGY4', 'P26', 'CGY4', '1MODEL_CGY4_ID_12345678901234', 'A1', 'Plan ship', 'Check sheet PK', 'active', '#6366f1', '2027-01-01T00:00:00Z'],
  ]);

  const a1Sheet = createMockSheet('A1', a1Rows, a1Formulas);
  const planSheet = createMockSheet('Plan ship', planRows, planFormulas);
  const pkSheet = createMockSheet('Check sheet PK', pkRows, []);

  const modelSs = createSpreadsheet('1MODEL_CGY4_ID_12345678901234', 'P26 CGY4', {
    A1: a1Sheet,
    'Plan ship': planSheet,
    'Check sheet PK': pkSheet,
  });
  const centralSs = createSpreadsheet('1CENTRAL_DB_ID_12345678901234', 'SHIPPING[G]', {
    _Models: modelsSheet,
  });

  const ssMap = new Map([
    [modelSs.getId(), modelSs],
    [centralSs.getId(), centralSs],
  ]);
  const cacheStore = new Map();
  const props = {
    JWT_SECRET: TEST_SECRET,
    REGISTRY_SPREADSHEET_ID: centralSs.getId(),
    SPREADSHEET_ID: modelSs.getId(),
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
      base64EncodeWebSafe: (bytesOrStr) => {
        const buf = Array.isArray(bytesOrStr)
          ? Buffer.from(bytesOrStr.map((b) => (b < 0 ? b + 256 : b)))
          : Buffer.from(String(bytesOrStr), 'utf8');
        return buf.toString('base64url');
      },
      base64Decode: (s) => Array.from(Buffer.from(String(s), 'base64')),
      base64DecodeWebSafe: (s) => Array.from(Buffer.from(String(s), 'base64url')),
      newBlob: (bytes) => ({
        getDataAsString: () =>
          Buffer.from(bytes.map((b) => (b < 0 ? b + 256 : b))).toString('utf8'),
      }),
      computeHmacSha256Signature: (data, secret) =>
        Array.from(crypto.createHmac('sha256', String(secret)).update(String(data)).digest()),
      Charset: { UTF_8: 'UTF_8' },
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = String(v); },
      }),
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => (cacheStore.has(k) ? cacheStore.get(k) : null),
        put: (k, v) => { cacheStore.set(k, String(v)); },
        remove: (k) => { cacheStore.delete(k); },
      }),
    },
    LockService: {
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }),
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({ getContent: () => txt, setMimeType() { return this; } }),
    },
    SpreadsheetApp: {
      CopyPasteType: { PASTE_FORMULA: 'PASTE_FORMULA', PASTE_FORMAT: 'PASTE_FORMAT', PASTE_VALUES: 'PASTE_VALUES' },
      openById: (id) => {
        const ss = ssMap.get(id);
        if (!ss) throw new Error(`Missing spreadsheet: ${id}`);
        return ss;
      },
      getActiveSpreadsheet: () => modelSs,
      flush: () => {},
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(GAS_SOURCE, sandbox);

  const post = (body) =>
    JSON.parse(
      sandbox.doPost({ postData: { contents: JSON.stringify(body) } }).getContent(),
    );

  return { sandbox, post, a1Sheet, planSheet, pkSheet, modelsSheet, modelSs, centralSs, cacheStore };
}

// =========================================================================
// 1. REAL HS256 JWT AUTHZ GATE ON ALL 6 ADMIN-ONLY ACTIONS
// =========================================================================
test('ALL 6 Admin endpoints reject missing, expired, tampered, and non-admin JWT tokens', () => {
  const { post, modelSs } = createEnv();
  const ssId = modelSs.getId();
  const badCases = [
    ['missing', '', 'AUTH_REQUIRED'],
    ['expired', makeAdminToken(-60), 'TOKEN_EXPIRED'],
    ['non-admin', makeUserToken(600), 'FORBIDDEN_ADMIN_ONLY'],
    ['tampered', makeAdminToken(600).slice(0, -3) + 'xxx', 'TOKEN_INVALID'],
  ];

  const actions = [
    { action: 'upsertModel', mode: 'create', project: 'P27', modelName: 'NEW1', spreadsheetId: '1NEW_SHEET_ID_1234567890123456' },
    { action: 'setModelStatus', modelKey: 'P26_CGY4', status: 'archived' },
    { action: 'appendOrderPacking', source: 'manual', spreadsheetId: ssId, rows: [{ shipDate: '2027-01-10', sku: 'SKU-FIRST', qty: 10, dn: '8690001' }] },
    { action: 'updateOrderPackingRow', spreadsheetId: ssId, originalMatch: { rowNumber: 3, sku: 'SKU-FIRST', dn: '86800001' }, updatedRow: { shipDate: '2027-01-05', sku: 'SKU-FIRST', qty: 120, dn: '86800001' } },
    { action: 'upsertA1Row', mode: 'create', spreadsheetId: ssId, item: { model: 'CGY4', sku: 'SKU-X', ct: 10, boxPerLayer: 4, layerPerPallet: 3 } },
    { action: 'deleteA1Row', spreadsheetId: ssId, targetMatch: { sku: 'SKU-FIRST' } },
  ];

  for (const [label, tok, expectedErr] of badCases) {
    for (const payload of actions) {
      const res = post({ ...payload, authToken: tok });
      assert.equal(res.ok, false, `${payload.action} must reject ${label} JWT`);
      assert.equal(res.error, expectedErr, `${payload.action} (${label}) expected ${expectedErr}, got ${res.error}`);
    }
  }
});

// =========================================================================
// 2. ADMIN: PLAN SHIP MANUAL APPEND + UPDATE FIRST / MIDDLE / LAST + CONFLICTS
// =========================================================================
test('Admin manual appendOrderPacking appends cleanly at exact end row (ignoring whitespace) & rejects deleteOrderPacking', () => {
  const { post, planSheet, modelSs } = createEnv();
  const token = makeAdminToken();
  const ssId = modelSs.getId();

  // Add trailing blank/NBSP row (row 6) — real last data row is STILL 5 -> must append at row 6, NOT 7!
  planSheet._rows.push(['', '', '', '', '', '', '', '  \u00A0  ', '', '   ']);

  const res = post({
    action: 'appendOrderPacking',
    source: 'manual',
    authToken: token,
    spreadsheetId: ssId,
    planRows: [
      { shipDate: '2027-01-12', sku: '  SKU-LAST  ', qty: 240, dn: ' 86800099 ', remark: '  thêm tay  ', country: 'us', forwarder: 'DGF', ncuCu: 'cu' },
    ],
    pkRows: [
      { shipDate: '2027-01-12', sku: 'SKU-LAST', dn: '86800099', palletQty: 240 },
    ],
  });
  assert.equal(res.ok, true, JSON.stringify(res));
  assert.equal(planSheet._rows[5][7], 'SKU-LAST', 'Must write trimmed SKU at row 6 (not row 7)');
  assert.equal(planSheet._rows[5][8], 240);
  assert.equal(planSheet._rows[5][9], 86800099);

  // Confirm no delete Plan endpoint exists (user explicitly asked to remove delete Plan)
  const delRes = post({ action: 'deleteOrderPackingRow', authToken: token, spreadsheetId: ssId, rowNumber: 3 });
  assert.equal(delRes.ok, false);
  assert.match(delRes.error, /UNKNOWN|INVALID/i);
});

test('Admin updateOrderPackingRow E2E: FIRST (expand 1->3), MIDDLE (shrink 2->1 + remark merge), LAST (date + remark clear + conflict)', () => {
  const { post, planSheet, pkSheet, modelSs } = createEnv();
  const token = makeAdminToken();
  const ssId = modelSs.getId();

  // ---- CASE 1: FIRST row (row 3: SKU-FIRST, 100 -> 300, expand PK 1 -> 3 rows) ----
  const rFirst = post({
    action: 'updateOrderPackingRow',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { rowNumber: 3, sku: 'SKU-FIRST', dn: '86800001', qty: 100, shipDate: '2027-01-05' },
    updatedRow: { shipDate: '2027-01-05', sku: 'SKU-FIRST', qty: 300, dn: '86800001', remark: 'first note', country: 'US', forwarder: 'DGF', ncuCu: 'CU' },
    pkRows: [
      { sku: 'SKU-FIRST', dn: '86800001', palletQty: 60 },
      { sku: 'SKU-FIRST', dn: '86800001', palletQty: 120 },
      { sku: 'SKU-FIRST', dn: '86800001', palletQty: 120 },
    ],
  });
  assert.equal(rFirst.ok, true, JSON.stringify(rFirst));
  assert.equal(rFirst.data.pkResult.action, 'expand');
  assert.equal(planSheet._rows[2][8], 300);
  assert.match(String(planSheet._rows[2][10]), /first note/);
  assert.equal(pkSheet._rows[5][14], 60);
  assert.equal(pkSheet._rows[6][14], 120);
  assert.equal(pkSheet._rows[7][14], 120);
  // Neighbor MIDDLE shifted down from row 7-8 to row 9-10 intact!
  assert.equal(pkSheet._rows[8][7], 86800002);
  assert.equal(pkSheet._rows[9][7], 86800002);

  // ---- CASE 2: MIDDLE row (row 4: SKU-MID, 300 -> 150, shrink PK 2 -> 1 row) ----
  const rMid = post({
    action: 'updateOrderPackingRow',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { rowNumber: 4, sku: 'SKU-MID', dn: '86800002', qty: 300, shipDate: '2027-01-06' },
    updatedRow: { shipDate: '2027-01-06', sku: 'SKU-MID', qty: 150, dn: '86800002', remark: 'mid note', country: 'UK', forwarder: 'DSV', ncuCu: 'NCU' },
    pkRows: [{ sku: 'SKU-MID', dn: '86800002', palletQty: 150 }],
  });
  assert.equal(rMid.ok, true, JSON.stringify(rMid));
  assert.equal(rMid.data.pkResult.action, 'shrink');
  assert.equal(planSheet._rows[3][8], 150);
  assert.match(String(planSheet._rows[3][10]), /mid note/);
  assert.equal(pkSheet._rows[8][14], 150);
  // LAST row pulled up to row 10 intact!
  assert.equal(pkSheet._rows[9][7], 86800003);
  assert.equal(pkSheet._rows[9][14], 200);

  // ---- CASE 3: LAST row — Optimistic lock ROW_CONFLICT then forceOverwrite ----
  const rConflict = post({
    action: 'updateOrderPackingRow',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { rowNumber: 5, sku: 'SKU-LAST', dn: '86800003', qty: 200, shipDate: '2027-01-07', expected: { qty: 999 } },
    updatedRow: { shipDate: '2027-01-09', sku: 'SKU-LAST', qty: 240, dn: '86800003', remark: 'last note', country: 'CA', forwarder: 'DHL Express', ncuCu: 'CU' },
    pkRows: [{ sku: 'SKU-LAST', dn: '86800003', palletQty: 240 }],
  });
  assert.equal(rConflict.ok, false);
  assert.equal(rConflict.error, 'ROW_CONFLICT');
  assert.equal(planSheet._rows[4][8], 200, 'Conflict must NOT overwrite');

  const rForce = post({
    action: 'updateOrderPackingRow',
    authToken: token,
    spreadsheetId: ssId,
    forceOverwrite: true,
    originalMatch: { rowNumber: 5, sku: 'SKU-LAST', dn: '86800003', qty: 200, shipDate: '2027-01-07', expected: { qty: 999 } },
    updatedRow: { shipDate: '2027-01-09', sku: 'SKU-LAST', qty: 240, dn: '86800003', remark: 'last note', country: 'CA', forwarder: 'DHL Express', ncuCu: 'CU' },
    pkRows: [{ sku: 'SKU-LAST', dn: '86800003', palletQty: 240 }],
  });
  assert.equal(rForce.ok, true, JSON.stringify(rForce));
  assert.equal(planSheet._rows[4][8], 240);
  assert.equal(pkSheet._rows[9][14], 240);
  assert.ok(planSheet._formats.some((f) => f.row === 5 && f.col === 4 && f.fmt === 'mm/dd/yyyy'));

  // ---- CASE 4: Clearing remark alone wipes remark cleanly ----
  const rClear = post({
    action: 'updateOrderPackingRow',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { rowNumber: 5, sku: 'SKU-LAST', dn: '86800003', qty: 240, shipDate: '2027-01-09' },
    updatedRow: { shipDate: '2027-01-09', sku: 'SKU-LAST', qty: 240, dn: '86800003', remark: '', country: 'CA', forwarder: 'DHL Express', ncuCu: 'CU' },
    pkRows: [{ sku: 'SKU-LAST', dn: '86800003', palletQty: 240 }],
  });
  assert.equal(rClear.ok, true);
  assert.equal(planSheet._rows[4][10], '');

  // ---- CASE 5: Formula columns in Plan ship remain untouched ----
  assert.equal(planSheet._formulas[2][0], '=H3');
  assert.equal(planSheet._formulas[3][1], '=E4=H4');
  assert.equal(planSheet._formulas[4][2], '=WEEKNUM(D5,2)');
});

// =========================================================================
// 3. ADMIN: MASTER A1 CREATE / UPDATE / DELETE AT FIRST, MIDDLE, LAST
// =========================================================================
test('Admin Master A1 E2E CRUD via doPost: CREATE, UPDATE (FIRST/MID/LAST + conflict), DELETE (FIRST/MID/LAST)', () => {
  const { post, a1Sheet, modelSs } = createEnv();
  const token = makeAdminToken();
  const ssId = modelSs.getId();

  // CREATE -> appends at row 6, keeps formulas, rejects duplicate
  const rCreate = post({
    action: 'upsertA1Row',
    mode: 'create',
    authToken: token,
    spreadsheetId: ssId,
    rowData: { model: 'CGY4', sku: 'SKU-ADDED', ct: 15, boxPerLayer: 8, layerPerPallet: 3, palletSize: '1200x1000' },
  });
  assert.equal(rCreate.ok, true, JSON.stringify(rCreate));
  assert.equal(rCreate.data.rowNumber, 6);
  assert.equal(a1Sheet._rows[5][2], 'SKU-ADDED');
  assert.equal(a1Sheet._rows[5][0], 4);

  const rDup = post({
    action: 'upsertA1Row',
    mode: 'create',
    authToken: token,
    spreadsheetId: ssId,
    rowData: { model: 'CGY4', sku: 'SKU-ADDED', ct: 10, boxPerLayer: 4, layerPerPallet: 3 },
  });
  assert.equal(rDup.ok, false);
  assert.match(rDup.error, /SKU_EXISTS/);

  // UPDATE FIRST (row 3) + preserve formula
  const rUpdFirst = post({
    action: 'upsertA1Row',
    mode: 'update',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { sku: 'SKU-FIRST' },
    rowData: { model: 'CGY4', sku: 'SKU-FIRST', ct: 12, boxPerLayer: 4, layerPerPallet: 3, palletSize: '1200x1000' },
  });
  assert.equal(rUpdFirst.ok, true, JSON.stringify(rUpdFirst));
  assert.equal(a1Sheet._rows[2][3], 12);
  assert.equal(a1Sheet._formulas[2][6], '=E3*F3');

  // UPDATE MIDDLE (row 4) with ROW_CONFLICT & forceOverwrite
  const rMidConflict = post({
    action: 'upsertA1Row',
    mode: 'update',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { sku: 'SKU-MID', expected: { ct: 99 } },
    rowData: { model: 'CGY4', sku: 'SKU-MID-REN', ct: 20, boxPerLayer: 5, layerPerPallet: 3 },
  });
  assert.equal(rMidConflict.ok, false);
  assert.equal(rMidConflict.error, 'ROW_CONFLICT');

  const rMidForce = post({
    action: 'upsertA1Row',
    mode: 'update',
    authToken: token,
    spreadsheetId: ssId,
    forceOverwrite: true,
    originalMatch: { sku: 'SKU-MID', expected: { ct: 99 } },
    rowData: { model: 'CGY4', sku: 'SKU-MID-REN', ct: 20, boxPerLayer: 5, layerPerPallet: 3 },
  });
  assert.equal(rMidForce.ok, true, JSON.stringify(rMidForce));
  assert.equal(a1Sheet._rows[3][2], 'SKU-MID-REN');

  // UPDATE LAST (row 6: SKU-ADDED)
  const rUpdLast = post({
    action: 'upsertA1Row',
    mode: 'update',
    authToken: token,
    spreadsheetId: ssId,
    originalMatch: { sku: 'SKU-ADDED' },
    rowData: { model: 'CGY4', sku: 'SKU-ADDED', ct: 30, boxPerLayer: 8, layerPerPallet: 3 },
  });
  assert.equal(rUpdLast.ok, true);
  assert.equal(a1Sheet._rows[5][3], 30);

  // DELETE MIDDLE -> LAST -> FIRST, renumber TT accurately each time
  const dMid = post({ action: 'deleteA1Row', authToken: token, spreadsheetId: ssId, targetMatch: { sku: 'SKU-MID-REN' } });
  assert.equal(dMid.ok, true, JSON.stringify(dMid));
  assert.equal(a1Sheet._rows.slice(2).map((r) => r[0]).join(','), '1,2,3');

  const dLast = post({ action: 'deleteA1Row', authToken: token, spreadsheetId: ssId, targetMatch: { sku: 'SKU-ADDED' } });
  assert.equal(dLast.ok, true);
  assert.equal(a1Sheet._rows.slice(2).map((r) => r[0]).join(','), '1,2');

  const dFirst = post({ action: 'deleteA1Row', authToken: token, spreadsheetId: ssId, targetMatch: { sku: 'SKU-FIRST' } });
  assert.equal(dFirst.ok, true);
  assert.equal(a1Sheet._rows.slice(2).map((r) => r[0]).join(','), '1');
  assert.equal(a1Sheet._rows[2][2], 'SKU-LAST');

  // Deleting already-deleted SKU returns SKU_NOT_FOUND
  const dMissing = post({ action: 'deleteA1Row', authToken: token, spreadsheetId: ssId, targetMatch: { sku: 'SKU-FIRST' } });
  assert.equal(dMissing.ok, false);
  assert.equal(dMissing.error, 'SKU_NOT_FOUND');
});

// =========================================================================
// 4. ADMIN: MODEL REGISTRY CREATE / UPDATE / ARCHIVE / RESTORE
// =========================================================================
test('Admin upsertModel & setModelStatus E2E via doPost (rejects duplicates, archives & restores)', () => {
  const { post } = createEnv();
  const token = makeAdminToken();

  const mCreate = post({
    action: 'upsertModel',
    authToken: token,
    mode: 'create',
    project: 'P27',
    modelName: 'XYZ4',
    spreadsheetId: '1NEW_XYZ4_SHEET_123456789012345',
    color: '#0ea5e9',
  });
  assert.equal(mCreate.ok, true, JSON.stringify(mCreate));
  assert.equal(mCreate.data.models.length, 2);

  // Duplicate modelKey rejected
  const mDupKey = post({
    action: 'upsertModel',
    authToken: token,
    mode: 'create',
    project: 'P27',
    modelName: 'XYZ4',
    spreadsheetId: '1OTHER_SHEET_ID_123456789012345',
  });
  assert.equal(mDupKey.ok, false);
  assert.match(mDupKey.error, /MODEL_EXISTS/);

  // Duplicate spreadsheetId rejected
  const mDupSheet = post({
    action: 'upsertModel',
    authToken: token,
    mode: 'create',
    project: 'P27',
    modelName: 'ABC4',
    spreadsheetId: '1NEW_XYZ4_SHEET_123456789012345',
  });
  assert.equal(mDupSheet.ok, false);
  assert.match(mDupSheet.error, /MODEL_SHEET_DUPLICATE/);

  // Update model name & color
  const mUpd = post({
    action: 'upsertModel',
    authToken: token,
    mode: 'update',
    originalKey: 'P27_XYZ4',
    project: 'P27',
    modelName: 'XYZ4-PRO',
    spreadsheetId: '1NEW_XYZ4_SHEET_123456789012345',
    color: '#10b981',
  });
  assert.equal(mUpd.ok, true, JSON.stringify(mUpd));
  assert.equal(mUpd.data.model.modelName, 'XYZ4-PRO');

  // Archive then restore
  const mArch = post({ action: 'setModelStatus', authToken: token, modelKey: 'P27_XYZ4', status: 'archived' });
  assert.equal(mArch.ok, true);
  assert.equal(mArch.data.models.find((m) => m.modelKey === 'P27_XYZ4').status, 'archived');

  const mRest = post({ action: 'setModelStatus', authToken: token, modelKey: 'P27_XYZ4', status: 'active' });
  assert.equal(mRest.ok, true);
  assert.equal(mRest.data.models.find((m) => m.modelKey === 'P27_XYZ4').status, 'active');
});
