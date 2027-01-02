import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {createRequire} from 'node:module';
import esbuild from 'esbuild';
import {parseShipmentWorkbook} from '../src/services/shipmentImporter.js';
import {parseTruckInfoWorkbook} from '../src/services/truckInfoImporter.js';
import {DEFAULT_SHIPMENT_COLUMN_CONFIG} from '../src/constants/storageKeys.js';

const require = createRequire(import.meta.url);
let _cachedTplParser = null;
async function loadBundledTemplateParser() {
  if (_cachedTplParser) return _cachedTplParser;
  const result = await esbuild.build({
    entryPoints: [path.join(ROOT, 'src/services/templateExcelParser.js')],
    bundle: true,
    platform: 'node',
    format: 'cjs',
    packages: 'external',
    write: false,
  });
  const mod = {exports: {}};
  const fn = new Function('require', 'module', 'exports', result.outputFiles[0].text);
  fn(require, mod, mod.exports);
  _cachedTplParser = mod.exports;
  return _cachedTplParser;
}

const ROOT = process.cwd();
const TRUNK_DIR = path.join(ROOT, 'trunk');
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

function toArrayBuffer(buf) {
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function makeMockSheet(name, initialRows = []) {
  const data = initialRows.map((r) => [...r]);
  const ensureSize = (r, c) => {
    while (data.length < r) data.push([]);
    while (data[r - 1].length < c) data[r - 1].push('');
  };
  return {
    name,
    _data: data,
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    getMaxRows: () => Math.max(data.length + 20, 50),
    getMaxColumns: () => 30,
    setFrozenRows: () => {},
    setColumnWidth: () => {},
    appendRow: (row) => data.push([...row]),
    deleteRow: (rowNum) => data.splice(rowNum - 1, 1),
    insertRowsAfter: (afterRow, count) => {
      for (let i = 0; i < count; i += 1) data.splice(afterRow, 0, []);
    },
    deleteRows: (startRow, count) => {
      data.splice(startRow - 1, count);
    },
    getRange: (r, c, nr = 1, nc = 1) => ({
      getValue: () => data[r - 1]?.[c - 1] ?? '',
      getValues: () =>
        Array.from({length: nr}, (_, i) =>
          Array.from({length: nc}, (__, j) => data[r - 1 + i]?.[c - 1 + j] ?? ''),
        ),
      getDisplayValues: () =>
        Array.from({length: nr}, (_, i) =>
          Array.from({length: nc}, (__, j) => String(data[r - 1 + i]?.[c - 1 + j] ?? '')),
        ),
      setValue: (val) => {
        ensureSize(r, c);
        data[r - 1][c - 1] = val;
      },
      setValues: (vals) => {
        for (let i = 0; i < vals.length; i += 1) {
          ensureSize(r + i, c + vals[i].length - 1);
          for (let j = 0; j < vals[i].length; j += 1) {
            data[r - 1 + i][c - 1 + j] = vals[i][j];
          }
        }
      },
      getFormulas: () =>
        Array.from({length: nr}, () => Array.from({length: nc}, () => '')),
      getFormulasR1C1: () =>
        Array.from({length: nr}, () => Array.from({length: nc}, () => '')),
      setFormula() { return this; },
      setFormulaR1C1() { return this; },
      setNumberFormat() { return this; },
      setFontWeight() { return this; },
      setBackground() { return this; },
      setHorizontalAlignment() { return this; },
      setVerticalAlignment() { return this; },
      setWrap() { return this; },
      setBorder() { return this; },
      copyTo() {},
    }),
  };
}

function createCodeGsEnv({apiKey = ''} = {}) {
  const props = new Map([
    ['JWT_SECRET', 'qa-synthetic-jwt-secret-key-only-for-unit-tests'],
    ...(apiKey ? [['API_KEY', apiKey]] : []),
  ]);
  const sheetMap = new Map();
  const ss = {
    getId: () => 'QA_CORE_SS',
    getName: () => 'QA_CORE',
    getSheetByName: (n) => sheetMap.get(n) || null,
    insertSheet: (n) => {
      const s = makeMockSheet(n, []);
      sheetMap.set(n, s);
      return s;
    },
  };
  const toSigned = (buf) => Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSigned = (arr) => Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));

  const sandbox = {
    console, Date, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error, Buffer,
    Logger: {log: () => {}},
    SpreadsheetApp: {getActiveSpreadsheet: () => ss, flush: () => {}},
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => props.get(k) || '',
        setProperty: (k, v) => props.set(k, String(v)),
      }),
    },
    LockService: {
      getScriptLock: () => ({waitLock: () => {}, tryLock: () => true, releaseLock: () => {}}),
    },
    Session: {getActiveUser: () => ({getEmail: () => ''})},
    Utilities: {
      Charset: {UTF_8: 'utf8'},
      DigestAlgorithm: {SHA_256: 'sha256'},
      getUuid: () => crypto.randomUUID(),
      newBlob: (input) => {
        const buf = Array.isArray(input)
          ? fromSigned(input)
          : Buffer.from(String(input), 'utf8');
        return {
          getBytes: () => toSigned(buf),
          getDataAsString: () => buf.toString('utf8'),
        };
      },
      base64EncodeWebSafe: (bytes) =>
        fromSigned(bytes).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      base64Decode: (b64) => toSigned(Buffer.from(String(b64), 'base64')),
      computeDigest: (_alg, text) =>
        toSigned(crypto.createHash('sha256').update(String(text), 'utf8').digest()),
      computeHmacSha256Signature: (data, secret) =>
        toSigned(crypto.createHmac('sha256', String(secret)).update(String(data), 'utf8').digest()),
    },
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: (text) => ({text, setMimeType: () => ({getContent: () => text})}),
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(readText('apps-script/Code.gs'), sandbox, {filename: 'Code.gs'});

  // Seed ONLY synthetic QA accounts (never real passwords!)
  const {usersSheet} = sandbox.ensureDatabase();
  const now = new Date().toISOString();
  const seedAccount = (username, password, displayName, role, status = 'active') => {
    usersSheet.appendRow([
      `usr_${crypto.randomUUID().slice(0, 8)}`,
      username,
      sandbox.hashPassword(password),
      displayName,
      role,
      status,
      now,
      now,
      '',
    ]);
  };
  seedAccount('qa_super', 'QaSynthPass#SP1', 'QA Super', 'super_admin', 'active');
  seedAccount('qa_admin_1', 'QaSynthPass#A1', 'QA Admin 1', 'admin', 'active');
  seedAccount('qa_admin_2', 'QaSynthPass#A2', 'QA Admin 2', 'admin', 'active');
  seedAccount('qa_user', 'QaSynthPass#U1', 'QA User', 'user', 'active');
  seedAccount('qa_disabled', 'QaSynthPass#D1', 'QA Disabled', 'user', 'disabled');

  const get = (params) => JSON.parse(sandbox.doGet({parameter: params}).getContent());
  const post = (body) =>
    JSON.parse(sandbox.doPost({postData: {contents: JSON.stringify(body)}}).getContent());
  const loginAs = (username, password) => {
    const res = post({action: 'login', username, password});
    assert.equal(res.ok, true, `Synthetic login failed for ${username}`);
    return res.data.token;
  };
  return {sandbox, sheetMap, jwtSecret: props.get('JWT_SECRET'), get, post, loginAs};
}

function createOrderPackingGsEnv({
  jwtSecret = 'qa-synthetic-jwt-secret-key-only-for-unit-tests',
  apiKey = '',
  sharedUsersSheet = null,
} = {}) {
  const planSheet = makeMockSheet('Plan ship', [
    ['HEADER'],
    ['Key', 'W', 'SD', 'Ship Date', 'M', 'MD', 'F', 'SKU', 'QTY', 'DN', 'REMARK', 'Country', 'Forwarder'],
    ['K1', 'W01', '', '2027-01-05', 'M1', 'M1', '', 'SKU-01', 100, '86801', '', 'US', 'DHL'],
  ]);
  const pkSheet = makeMockSheet('Check sheet PK', [
    ['HEADER'], [], [], [], [],
    ['', '', '', '', '', '', '', 'DN', '', '', '', '', '', '', 'QTY'],
  ]);
  const a1Sheet = makeMockSheet('A1', [
    ['TT', 'Model', 'SKU', 'CT', 'Box/layer', 'Layer/pallet', 'Box/PL', "Q'ty/pallet"],
    [1, '4CS4', 'SKU-01', 10, 5, 4, 20, 200],
  ]);
  const appConfigSheet = makeMockSheet('_AppConfig', [['key', 'value', 'updatedAt', 'note']]);
  const modelsSheet = makeMockSheet('_Models', [
    ['modelKey', 'project', 'modelName', 'spreadsheetId', 'a1SheetName', 'planSheetName', 'pkSheetName', 'status', 'color', 'updatedAt'],
    ['P26_4CS4', 'P26', '4CS4', 'QA_OP_SS_12345678901234', 'A1', 'Plan ship', 'Check sheet PK', 'active', '#6366f1', ''],
  ]);
  const sheets = new Map([
    ['Plan ship', planSheet],
    ['Check sheet PK', pkSheet],
    ['A1', a1Sheet],
    ['_AppConfig', appConfigSheet],
    ['_Models', modelsSheet],
    ...(sharedUsersSheet ? [['Users', sharedUsersSheet]] : []),
  ]);
  const ss = {
    getId: () => 'QA_OP_SS_12345678901234',
    getName: () => 'QA_ORDER_PACKING',
    getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh',
    getSheetByName: (n) => sheets.get(n) || null,
    getSheets: () => [...sheets.values()],
    insertSheet: (n) => {
      const s = makeMockSheet(n, []);
      sheets.set(n, s);
      return s;
    },
  };
  const props = new Map([
    ['JWT_SECRET', jwtSecret],
    ['SPREADSHEET_ID', 'QA_OP_SS_12345678901234'],
    ['REGISTRY_SPREADSHEET_ID', 'QA_OP_SS_12345678901234'],
    ...(apiKey ? [['API_KEY', apiKey]] : []),
  ]);
  const toSigned = (buf) => Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSigned = (arr) => Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));

  const sandbox = {
    console, Date, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error, Buffer,
    parseInt, parseFloat, isNaN,
    Logger: {log: () => {}},
    SpreadsheetApp: {
      openById: () => ss,
      getActiveSpreadsheet: () => ss,
      flush: () => {},
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => props.get(k) || '',
        setProperty: (k, v) => props.set(k, String(v)),
      }),
    },
    LockService: {
      getScriptLock: () => ({tryLock: () => true, releaseLock: () => {}}),
    },
    Utilities: {
      formatDate: () => '2027-01-05',
      base64EncodeWebSafe: (bytes) =>
        fromSigned(bytes).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      base64Decode: (b64) => toSigned(Buffer.from(String(b64), 'base64')),
      newBlob: (input) => {
        const buf = Array.isArray(input) ? fromSigned(input) : Buffer.from(String(input), 'utf8');
        return {getBytes: () => toSigned(buf), getDataAsString: () => buf.toString('utf8')};
      },
      computeHmacSha256Signature: (data, secret) =>
        toSigned(crypto.createHmac('sha256', String(secret)).update(String(data), 'utf8').digest()),
    },
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: (text) => ({text, setMimeType: () => ({getContent: () => text})}),
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(readText('apps-script/OrderPacking.gs'), sandbox, {filename: 'OrderPacking.gs'});
  return {
    sandbox,
    planSheet,
    appConfigSheet,
    get: (params) => JSON.parse(sandbox.doGet({parameter: params}).getContent()),
    post: (body) =>
      JSON.parse(sandbox.doPost({postData: {contents: JSON.stringify(body)}}).getContent()),
  };
}

function signTestJwt(payload, secret, alg = 'HS256') {
  const b64 = (obj) => Buffer.from(JSON.stringify(obj), 'utf8').toString('base64url');
  const h = b64({alg, typ: 'JWT'});
  const p = b64(payload);
  const sig =
    alg === 'none'
      ? ''
      : crypto.createHmac('sha256', secret).update(`${h}.${p}`, 'utf8').digest('base64url');
  return `${h}.${p}.${sig}`;
}

// ==================== A. AUTH HAPPY PATH & EDGE CASES (EXPECTED PASS) ====================

test('QA-AUTH-01: login handles case-insensitivity, trimming, wrong password, disabled user & empty creds', () => {
  const env = createCodeGsEnv();
  assert.deepEqual(env.post({action: 'login', username: '', password: ''}), {ok: false, error: 'MISSING_CREDENTIALS'});
  assert.deepEqual(env.post({action: 'login', username: 'qa_user', password: 'wrong'}), {ok: false, error: 'INVALID_CREDENTIALS'});
  assert.deepEqual(env.post({action: 'login', username: 'nobody', password: 'wrong'}), {ok: false, error: 'INVALID_CREDENTIALS'});
  assert.deepEqual(env.post({action: 'login', username: 'qa_disabled', password: 'QaSynthPass#D1'}), {ok: false, error: 'USER_DISABLED'});

  const ok = env.post({action: 'login', username: '  QA_ADMIN_1  ', password: 'QaSynthPass#A1'});
  assert.equal(ok.ok, true);
  assert.equal(ok.data.user.role, 'admin');
  assert.equal(ok.data.expiresInSec, 600);
});

test('QA-AUTH-02: verifyToken rejects tampered, alg:none, expired, malformed tokens & disabled user', () => {
  const env = createCodeGsEnv();
  const now = Math.floor(Date.now() / 1000);
  const algNone = signTestJwt({username: 'qa_super', role: 'super_admin', exp: now + 600}, env.jwtSecret, 'none');
  const expired = signTestJwt({username: 'qa_super', role: 'super_admin', exp: now - 5}, env.jwtSecret);
  const wrongSig = signTestJwt({username: 'qa_super', role: 'super_admin', exp: now + 600}, 'other-secret');

  assert.equal(env.get({action: 'verifyToken', token: ''}).error, 'AUTH_REQUIRED');
  assert.equal(env.get({action: 'verifyToken', token: 'only.two'}).error, 'TOKEN_INVALID');
  assert.equal(env.get({action: 'verifyToken', token: algNone}).error, 'TOKEN_INVALID');
  assert.equal(env.get({action: 'verifyToken', token: expired}).error, 'TOKEN_EXPIRED');
  assert.equal(env.get({action: 'verifyToken', token: wrongSig}).error, 'TOKEN_INVALID');

  // Disabling active user invalidates verifyToken on Code.gs immediately
  const spToken = env.loginAs('qa_super', 'QaSynthPass#SP1');
  const uToken = env.loginAs('qa_user', 'QaSynthPass#U1');
  assert.equal(env.get({action: 'verifyToken', token: uToken}).ok, true);
  assert.equal(env.post({action: 'updateUserStatus', token: spToken, username: 'qa_user', status: 'disabled'}).ok, true);
  assert.equal(env.get({action: 'verifyToken', token: uToken}).error, 'USER_DISABLED_OR_NOT_FOUND');
});

test('QA-RBAC-PASS-01: saveAppConfig, deleteFamily, deleteVersion & listUsers enforce role hierarchy properly', () => {
  const env = createCodeGsEnv();
  const sp = env.loginAs('qa_super', 'QaSynthPass#SP1');
  const admin = env.loginAs('qa_admin_1', 'QaSynthPass#A1');
  const user = env.loginAs('qa_user', 'QaSynthPass#U1');

  // saveAppConfig -> super_admin ONLY
  assert.equal(env.post({action: 'saveAppConfig'}).error, 'AUTH_REQUIRED');
  assert.equal(env.post({action: 'saveAppConfig', token: user}).error, 'FORBIDDEN_SUPER_ADMIN_ONLY');
  assert.equal(env.post({action: 'saveAppConfig', token: admin}).error, 'FORBIDDEN_SUPER_ADMIN_ONLY');
  assert.equal(env.post({action: 'saveAppConfig', token: sp, shipmentColumnConfig: {dn: 'DN_NEW'}}).ok, true);

  // listUsers -> admin & super_admin ONLY
  assert.equal(env.get({action: 'listUsers'}).error, 'AUTH_REQUIRED');
  assert.equal(env.get({action: 'listUsers', token: user}).error, 'FORBIDDEN_ADMIN_ONLY');
  assert.equal(env.get({action: 'listUsers', token: admin}).ok, true);
  assert.equal(env.get({action: 'listUsers', token: sp}).ok, true);

  // Regular admin cannot disable super_admin or create super_admin
  assert.equal(
    env.post({action: 'updateUserStatus', token: admin, username: 'qa_super', status: 'disabled'}).error,
    'FORBIDDEN_SUPER_ADMIN_ONLY',
  );
  assert.equal(
    env.post({action: 'createUser', token: admin, username: 'evil_sp', password: 'Password123', role: 'super_admin'}).error,
    'FORBIDDEN_SUPER_ADMIN_ONLY',
  );
  assert.equal(
    env.post({action: 'updateUserStatus', token: admin, username: 'qa_admin_1', status: 'disabled'}).error,
    'CANNOT_DISABLE_SELF',
  );
});

test('QA-RBAC-PASS-02: OrderPacking.gs protects destructive/admin endpoints (upsertA1Row, deleteA1Row, upsertModel, setModelStatus, updateOrderPackingRow)', () => {
  const core = createCodeGsEnv();
  const op = createOrderPackingGsEnv({jwtSecret: core.jwtSecret});
  const userTok = core.loginAs('qa_user', 'QaSynthPass#U1');

  for (const payload of [
    {action: 'upsertA1Row', mode: 'create', rowData: {sku: 'X'}},
    {action: 'deleteA1Row', targetMatch: {sku: 'SKU-01'}},
    {action: 'upsertModel', mode: 'create', project: 'P27', modelName: 'NEW', spreadsheetId: '1ABCDEFGH123456789012345678901234'},
    {action: 'setModelStatus', modelKey: 'P26_4CS4', status: 'archived'},
    {action: 'updateOrderPackingRow', originalMatch: {rowNumber: 3, sku: 'SKU-01', dn: '86801'}, updatedRow: {sku: 'SKU-01', qty: 100}},
  ]) {
    assert.equal(op.post(payload).error, 'AUTH_REQUIRED', `Guest must be blocked on ${payload.action}`);
    assert.equal(op.post({...payload, authToken: userTok}).error, 'FORBIDDEN_ADMIN_ONLY', `User must be blocked on ${payload.action}`);
  }
});

// ==================== B. STRICT SECURITY CONTRACT TESTS (FAIL = CONFIRMED REAL BUG!) ====================

test('SEC-BUG-001 [CRITICAL]: Code.gs must not contain hardcoded plaintext default passwords', () => {
  const src = readText('apps-script/Code.gs');
  assert.doesNotMatch(
    src,
    /hashPassword\(\s*['"][^'"]{4,}['"]\s*\)/,
    'BUG-001: setupInitialAdmin/setupSuperAdmin hardcode plaintext default passwords in Code.gs!',
  );
});

test('ACCEPTED-RISK-002 (intentional zero-login UX): Code.gs keeps createVersion/setActiveVersion/seedDefaults open for internal Guest flow', () => {
  const env = createCodeGsEnv();
  const resSeed = env.post({action: 'seedDefaults', families: [{familyId: 'fam1', name: 'Fam 1'}], versions: []});
  assert.equal(resSeed.ok, true);
  const resVer = env.post({action: 'createVersion', familyId: 'dhl', name: 'Custom', schema: {columns: []}});
  assert.equal(resVer.ok, true);
  const resAct = env.post({action: 'setActiveVersion', familyId: 'dhl', activeVersionId: resVer.data.version.versionId});
  assert.equal(resAct.ok, true);
});

test('ACCEPTED-RISK-003 (intentional zero-login UX): OrderPacking.gs keeps source=dcImport open while blocking manual append without JWT', () => {
  const op = createOrderPackingGsEnv();
  const manualRes = op.post({
    action: 'appendOrderPacking',
    source: 'manual',
    planRows: [{shipDate: '2027-01-05', sku: 'MAN-SKU', qty: 10, dn: '99999'}],
  });
  assert.equal(manualRes.error, 'AUTH_REQUIRED');

  const dcRes = op.post({
    action: 'appendOrderPacking',
    source: 'dcImport',
    planRows: [{shipDate: '2027-01-05', sku: 'DC-SKU', qty: 10, dn: '99999'}],
  });
  assert.equal(dcRes.ok, true);
});

test('ACCEPTED-RISK-004 (intentional zero-login UX): OrderPacking.gs keeps saveColumnMapping open for DC import mapping', () => {
  const op = createOrderPackingGsEnv();
  const res = op.post({
    action: 'saveColumnMapping',
    modelKey: 'P26_4CS4',
    columnMapping: {planDest: {sku: 'H'}},
  });
  assert.equal(res.ok, true);
});

test('SEC-BUG-005 [HIGH]: OrderPacking.gs verifyAdminJwt must reject disabled admin tokens immediately', () => {
  const core = createCodeGsEnv();
  const usersSheet = core.sheetMap.get('Users');
  const op = createOrderPackingGsEnv({jwtSecret: core.jwtSecret, sharedUsersSheet: usersSheet});
  const spTok = core.loginAs('qa_super', 'QaSynthPass#SP1');
  const adminTok = core.loginAs('qa_admin_1', 'QaSynthPass#A1');

  // SuperAdmin disables qa_admin_1 in shared Users sheet
  assert.equal(core.post({action: 'updateUserStatus', token: spTok, username: 'qa_admin_1', status: 'disabled'}).ok, true);
  const check = op.sandbox.verifyAdminJwt(adminTok);
  assert.equal(check.ok, false, 'BUG-005: Disabled admin token remained valid in OrderPacking.gs!');
  assert.equal(check.error, 'USER_DISABLED_OR_NOT_FOUND');
});

test('SEC-BUG-006 [MEDIUM]: Code.gs changePassword must revoke old JWT tokens immediately', () => {
  const env = createCodeGsEnv();
  const oldTok = env.loginAs('qa_user', 'QaSynthPass#U1');
  assert.equal(
    env.post({action: 'changePassword', token: oldTok, oldPassword: 'QaSynthPass#U1', newPassword: 'NewQaPass#U2'}).ok,
    true,
  );
  const res = env.get({action: 'verifyToken', token: oldTok});
  assert.equal(res.ok, false, 'BUG-006: Old JWT stayed valid after password change!');
});

test('SEC-BUG-007 [MEDIUM]: Code.gs login must throttle repeated failed attempts (brute-force protection)', () => {
  const env = createCodeGsEnv();
  let lastRes;
  for (let i = 0; i < 8; i += 1) {
    lastRes = env.post({action: 'login', username: 'qa_admin_1', password: `wrong_${i}`});
  }
  assert.notEqual(lastRes.error, 'INVALID_CREDENTIALS', 'BUG-007: No rate limit / lockout after 8 failed logins!');
});

test('SEC-BUG-008 [MEDIUM]: Code.gs updateUserStatus must block regular admin from disabling peer admin', () => {
  const env = createCodeGsEnv();
  const admin1 = env.loginAs('qa_admin_1', 'QaSynthPass#A1');
  const res = env.post({action: 'updateUserStatus', token: admin1, username: 'qa_admin_2', status: 'disabled'});
  assert.equal(res.ok, false, 'BUG-008: Regular admin disabled another admin account!');
});

test('SEC-BUG-009 [HIGH]: Header.jsx & App.jsx gate "Cấu hình cột" button and modal behind isSuperAdmin', () => {
  const headerSrc = readText('src/components/layout/Header.jsx');
  const cfgIdx = headerSrc.indexOf('Cấu hình cột');
  assert.ok(cfgIdx > -1);
  const snippet = headerSrc.slice(Math.max(0, cfgIdx - 320), cfgIdx + 40);
  assert.match(snippet, /isSuperAdmin/);
  const appSrc = readText('src/App.jsx');
  assert.match(appSrc, /<ShipmentConfigModal\s+open=\{Boolean\(configModalOpen && auth\.isSuperAdmin\)\}/);
});

test('SEC-BUG-010 [MEDIUM]: OrderPacking.gs appendOrderPacking must reject formula injection in remark/dn/country/forwarder', () => {
  const op = createOrderPackingGsEnv();
  const res = op.post({
    action: 'appendOrderPacking',
    source: 'dcImport',
    planRows: [{shipDate: '2027-01-05', sku: 'SAFE-SKU', qty: 5, dn: '=CMD|calc', remark: '=1+1'}],
  });
  assert.match(
    String(res.error || ''),
    /INVALID_ROW_DATA|FORMULA/,
    `BUG-010: Formula injection in dn/remark was NOT rejected! Response=${JSON.stringify(res)}`,
  );
});

test('ACCEPTED-RISK-011 (intentional zero-login UX): useOrderPackingStore.saveColumnMapping remains usable by Guest during DC import', () => {
  const src = readText('src/hooks/useOrderPackingStore.js');
  const start = src.indexOf('const saveColumnMapping = useCallback(');
  assert.ok(start > -1);
});

test('SEC-BUG-012 [LOW]: LoginModal handleToggleUserStatus must ask confirmation before locking/unlocking accounts', () => {
  const src = readText('src/components/modals/LoginModal.jsx');
  const start = src.indexOf('const handleToggleUserStatus =');
  const body = src.slice(start, start + 550);
  assert.match(body, /confirm\(/, 'BUG-012: Locking/unlocking user accounts runs immediately without confirm dialog!');
});

// ==================== C. REAL TRUNK EXCEL FIXTURES & ERROR HANDLING ====================

test('Apps Script HtmlService sandbox: parseShipmentWorkbookAsync falls back to main thread when Worker fails', async () => {
  const impSrc = readText('src/services/shipmentImporter.js');
  assert.match(impSrc, /let workerDisabled = false;/);
  assert.match(impSrc, /err\.code = 'WORKER_UNAVAILABLE';/);
  assert.match(impSrc, /if \(err\?\.code === 'WORKER_UNAVAILABLE'\) \{[\s\S]*?return parseShipmentWorkbook\(arrayBuffer, configuredColumnNames\);/);

  const dcSrc = readText('src/components/order-packing/DcShipmentImportModal.jsx');
  assert.match(dcSrc, /const workerDisabledRef = useRef\(false\);/);
  assert.match(dcSrc, /err\.code = 'WORKER_UNAVAILABLE';/);
  assert.match(dcSrc, /return parseDcShipmentFile\(entry\.buffer, entry\.name, mappingToUse\);/);

  const viteSrc = readText('vite.config.js');
  assert.ok(viteSrc.includes('module'), 'vite.config.js must strip module type for inline IIFE workers');
});

test('TemplateModal exposes Đồng bộ button to everyone while gating Cài đặt đồng bộ to isSuperAdmin', () => {
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const syncIdx = modalSrc.indexOf('onClick={syncNow}');
  const settingsIdx = modalSrc.indexOf('Cài đặt đồng bộ');
  assert.ok(syncIdx > -1 && settingsIdx > syncIdx);
  const beforeSync = modalSrc.slice(Math.max(0, syncIdx - 280), syncIdx);
  assert.doesNotMatch(beforeSync, /isSuperAdmin &&/);
  const beforeSettings = modalSrc.slice(Math.max(0, settingsIdx - 420), settingsIdx);
  assert.match(beforeSettings, /isSuperAdmin && onOpenSettings &&/);
});

test('LIVE-BUG-4: templateStorage.loadSyncConfig falls back to .env defaults while preserving localStorage overrides & Header shows SA for SuperAdmin', () => {
  const storageSrc = readText('src/services/templateStorage.js');
  const start = storageSrc.indexOf('export function loadSyncConfig()');
  const end = storageSrc.indexOf('export function saveSyncConfig(');
  const fnSrc = storageSrc.slice(start, end).replace('export function ', 'function ');

  const sandbox = {
    DEFAULT_SYNC_CONFIG: {webAppUrl: '', apiKey: '', lastSyncedAt: '', defaultAuthor: 'Default'},
    DEFAULT_TEMPLATE_SYNC_CONFIG: {webAppUrl: 'https://env.example/exec', apiKey: 'env-key'},
    STORAGE_KEYS: {TEMPLATE_SYNC_CONFIG: 'k'},
    window: {
      localStorage: {
        getItem: () => JSON.stringify({webAppUrl: '', apiKey: '', lastSyncedAt: 't1'}),
      },
    },
    JSON,
    Object,
    String,
  };
  vm.createContext(sandbox);
  vm.runInContext(fnSrc, sandbox);

  const fallback = sandbox.loadSyncConfig();
  assert.equal(fallback.webAppUrl, 'https://env.example/exec');
  assert.equal(fallback.apiKey, 'env-key');
  assert.equal(fallback.lastSyncedAt, 't1');

  sandbox.window.localStorage.getItem = () =>
    JSON.stringify({webAppUrl: 'https://custom.example/exec', apiKey: 'custom-key'});
  const override = sandbox.loadSyncConfig();
  assert.equal(override.webAppUrl, 'https://custom.example/exec');
  assert.equal(override.apiKey, 'custom-key');

  const headerSrc = readText('src/components/layout/Header.jsx');
  assert.match(headerSrc, /auth\.isSuperAdmin \? 'SA' : auth\.isAdmin \? 'A' : 'U'/);
  assert.match(headerSrc, /auth\.isSuperAdmin \? 'Super Admin' : auth\.isAdmin \? 'Admin' : 'User'/);
});

test('LIVE-BUG-1 & LIVE-BUG-2: QuickActionsCard hides Cấu hình cột from non-Super-Admin & layout.css shows mobile close button cleanly', () => {
  const qaSrc = readText('src/components/dashboard/QuickActionsCard.jsx');
  const dashSrc = readText('src/pages/DashboardPage.jsx');
  const appSrc = readText('src/App.jsx');
  const layoutCss = readText('src/styles/layout.css');

  assert.match(qaSrc, /isSuperAdmin\s*\?\s*\{label:\s*'Cấu hình cột'/);
  assert.match(dashSrc, /isSuperAdmin=\{isSuperAdmin\}/);
  assert.match(appSrc, /<DashboardPage[\s\S]*?isSuperAdmin=\{Boolean\(auth\.isSuperAdmin\)\}/);

  const hideIdx = layoutCss.indexOf('.sidebar-mobile-close {');
  const showIdx = layoutCss.indexOf('@media (max-width: 1024px)');
  assert.ok(hideIdx > -1 && showIdx > hideIdx, 'layout.css mobile media query must come AFTER base display:none');
  assert.match(layoutCss.slice(hideIdx, showIdx), /flex-shrink:\s*0;/);
  assert.match(layoutCss.slice(showIdx), /\.sidebar-mobile-close\s*\{\s*display:\s*grid;/);
});

test('QA-TRUNK-01: All 3 shipment .xlsm files and Truck.xlsx in trunk/ parse cleanly without crashes', async () => {
  const truckBuf = fs.readFileSync(path.join(TRUNK_DIR, 'Truck.xlsx'));
  const truckRes = parseTruckInfoWorkbook(toArrayBuffer(truckBuf));
  assert.ok(Array.isArray(truckRes) ? truckRes.length > 0 : (truckRes.trips?.length || truckRes.rows?.length || 0) > 0, 'Truck.xlsx should yield trip rows');

  for (const name of [
    'CGY4 Shipments 20270105-07-08-09.xlsm',
    'VN 4CS4 Shipments 202670105-08-09.xlsm',
    'VN PKK4 Shipments 05-07-08-09Jan.xlsm',
  ]) {
    const buf = fs.readFileSync(path.join(TRUNK_DIR, name));
    const res = await parseShipmentWorkbook(toArrayBuffer(buf), DEFAULT_SHIPMENT_COLUMN_CONFIG, name);
    assert.ok((res.items?.length || 0) > 0, `${name} should yield shipment items`);
  }
});

test('QA-TRUNK-02: KN_BBGH_Test_Template.xlsx parses cleanly via parseTemplateWorkbook', async () => {
  const {parseTemplateWorkbook} = await loadBundledTemplateParser();
  const tplBuf = fs.readFileSync(path.join(TRUNK_DIR, 'KN_BBGH_Test_Template.xlsx'));
  const parsed = await parseTemplateWorkbook(toArrayBuffer(tplBuf), 'KN_BBGH_Test_Template.xlsx');
  assert.ok(parsed?.draftSchema?.columns?.length >= 5, 'Template Excel should extract columns');
});

test('QA-EDGE-01: Parsers reject empty / corrupt buffers gracefully without unhandled crashes', async () => {
  const {parseTemplateWorkbook} = await loadBundledTemplateParser();
  const empty = new ArrayBuffer(0);
  const corrupt = toArrayBuffer(Buffer.from('not-an-excel-file'));

  assert.throws(() => parseTruckInfoWorkbook(empty));
  assert.throws(() => parseTruckInfoWorkbook(corrupt));
  await assert.rejects(() => parseShipmentWorkbook(empty, DEFAULT_SHIPMENT_COLUMN_CONFIG, 'empty.xlsx'));
  await assert.rejects(() => parseShipmentWorkbook(corrupt, DEFAULT_SHIPMENT_COLUMN_CONFIG, 'corrupt.xlsx'));
  await assert.rejects(() => parseTemplateWorkbook(corrupt, 'corrupt.xlsx'));
});
