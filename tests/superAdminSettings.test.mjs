import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {
  buildRouteHash,
  buildRouteUrl,
  parseRoute,
} from '../src/utils/appRoute.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

function makeMockSheet(name, initialRows = []) {
  const data = initialRows.map((r) => [...r]);
  const ensureSize = (r, c) => {
    while (data.length < r) data.push([]);
    while (data[r - 1].length < c) data[r - 1].push('');
  };
  return {
    name,
    _data: data,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    setFrozenRows: () => {},
    appendRow: (row) => data.push([...row]),
    deleteRow: (rowNum) => data.splice(rowNum - 1, 1),
    getRange: (r, c, nr = 1, nc = 1) => ({
      getValues: () => {
        const out = [];
        for (let i = 0; i < nr; i += 1) {
          const row = [];
          const src = data[r - 1 + i] || [];
          for (let j = 0; j < nc; j += 1) {
            row.push(src[c - 1 + j] ?? '');
          }
          out.push(row);
        }
        return out;
      },
      setValues: (vals) => {
        for (let i = 0; i < vals.length; i += 1) {
          ensureSize(r + i, c + vals[i].length - 1);
          for (let j = 0; j < vals[i].length; j += 1) {
            data[r - 1 + i][c - 1 + j] = vals[i][j];
          }
        }
      },
      setValue: (val) => {
        ensureSize(r, c);
        data[r - 1][c - 1] = val;
      },
    }),
  };
}

function createCodeGsEnv() {
  const code = readText('apps-script/Code.gs');
  const props = new Map([
    ['JWT_SECRET', 'super-admin-test-secret-key-xyz'],
    ['INIT_SUPER_ADMIN_PASSWORD', 'SynthSuperPass#1'],
  ]);
  const sheetMap = new Map();
  const ss = {
    getName: () => 'SHIPPING[G]',
    getSheetByName: (n) => sheetMap.get(n) || null,
    insertSheet: (n) => {
      const s = makeMockSheet(n, []);
      sheetMap.set(n, s);
      return s;
    },
  };
  const toSignedByteArray = (buf) => Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSignedByteArray = (arr) => Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));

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
          ? fromSignedByteArray(input)
          : Buffer.from(String(input), 'utf8');
        return {
          getBytes: () => toSignedByteArray(buf),
          getDataAsString: () => buf.toString('utf8'),
        };
      },
      base64EncodeWebSafe: (bytes) =>
        fromSignedByteArray(bytes).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      base64Decode: (b64) => toSignedByteArray(Buffer.from(String(b64), 'base64')),
      computeDigest: (_alg, text) =>
        toSignedByteArray(crypto.createHash('sha256').update(String(text), 'utf8').digest()),
      computeHmacSha256Signature: (data, secret) =>
        toSignedByteArray(
          crypto.createHmac('sha256', String(secret)).update(String(data), 'utf8').digest(),
        ),
    },
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: (text) => ({text, setMimeType: () => ({getContent: () => text})}),
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, {filename: 'Code.gs'});
  return {
    sandbox,
    sheetMap,
    jwtSecret: props.get('JWT_SECRET'),
    get: (params) => JSON.parse(sandbox.doGet({parameter: params}).getContent()),
    post: (body) =>
      JSON.parse(sandbox.doPost({postData: {contents: JSON.stringify(body)}}).getContent()),
  };
}

function signTestJwt(payload, secret) {
  const b64url = (obj) =>
    Buffer.from(JSON.stringify(obj), 'utf8')
      .toString('base64')
      .replace(/\+/g, '-')
      .replace(/\//g, '_')
      .replace(/=+$/g, '');
  const header = b64url({alg: 'HS256', typ: 'JWT'});
  const body = b64url(payload);
  const sig = crypto
    .createHmac('sha256', secret)
    .update(`${header}.${body}`, 'utf8')
    .digest('base64')
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/g, '');
  return `${header}.${body}.${sig}`;
}

test('setupSuperAdmin creates V1584553_SP from INIT_SUPER_ADMIN_PASSWORD & role super_admin idempotently', () => {
  const env = createCodeGsEnv();
  env.sandbox.setupSuperAdmin();
  // Calling twice must not duplicate rows
  env.sandbox.setupSuperAdmin();

  const usersData = env.sheetMap.get('Users')._data;
  assert.equal(usersData.length, 2); // header + 1 user
  assert.equal(usersData[1][1], 'v1584553_sp');
  assert.equal(usersData[1][3], 'V1584553_SP');
  assert.equal(usersData[1][4], 'super_admin');
  assert.equal(usersData[1][5], 'active');

  // Login works with Script Property password & case-insensitive username
  const loginRes = env.post({
    action: 'login',
    username: 'V1584553_SP',
    password: 'SynthSuperPass#1',
  });
  assert.equal(loginRes.ok, true);
  assert.equal(loginRes.data.user.role, 'super_admin');
  assert.ok(loginRes.data.token);
});

test('Code.gs protects saveAppConfig and super_admin accounts strictly while allowing super_admin everywhere', () => {
  const env = createCodeGsEnv();
  env.sandbox.setupSuperAdmin();
  const spToken = env.post({
    action: 'login',
    username: 'v1584553_sp',
    password: 'SynthSuperPass#1',
  }).data.token;

  // Super Admin creates a regular admin and regular user
  const adminCreate = env.post({
    action: 'createUser',
    token: spToken,
    username: 'helper_admin',
    password: 'Password123',
    displayName: 'Helper Admin',
    role: 'admin',
  });
  assert.equal(adminCreate.ok, true);
  assert.equal(adminCreate.data.user.role, 'admin');

  const userCreate = env.post({
    action: 'createUser',
    token: spToken,
    username: 'staff_user',
    password: 'Password123',
    displayName: 'Staff',
    role: 'user',
  });
  assert.equal(userCreate.ok, true);

  const adminToken = env.post({
    action: 'login',
    username: 'helper_admin',
    password: 'Password123',
  }).data.token;
  const userToken = env.post({
    action: 'login',
    username: 'staff_user',
    password: 'Password123',
  }).data.token;

  // saveAppConfig rejects guest, user, AND regular admin!
  assert.deepEqual(env.post({action: 'saveAppConfig', shipmentColumnConfig: {dn: 'X'}}), {
    ok: false,
    error: 'AUTH_REQUIRED',
  });
  assert.deepEqual(
    env.post({action: 'saveAppConfig', token: userToken, shipmentColumnConfig: {dn: 'X'}}),
    {ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'},
  );
  assert.deepEqual(
    env.post({action: 'saveAppConfig', token: adminToken, shipmentColumnConfig: {dn: 'X'}}),
    {ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'},
  );

  // Regular admin CANNOT disable super_admin or escalate a user to super_admin!
  assert.deepEqual(
    env.post({
      action: 'updateUserStatus',
      token: adminToken,
      username: 'v1584553_sp',
      status: 'disabled',
    }),
    {ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'},
  );
  assert.deepEqual(
    env.post({
      action: 'createUser',
      token: adminToken,
      username: 'evil_sp',
      password: 'Password123',
      displayName: 'Evil',
      role: 'super_admin',
    }),
    {ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'},
  );

  // Super Admin saves dynamic global config into _AppConfig and getAppConfig returns it
  const saveRes = env.post({
    action: 'saveAppConfig',
    token: spToken,
    shipmentColumnConfig: {date: 'ETD, Ship Date', dn: 'DN_NO'},
    orderPacking: {a1SheetName: 'MasterA1', planSheetName: 'Plan_New'},
  });
  assert.equal(saveRes.ok, true);
  assert.equal(saveRes.data.shipmentColumnConfig.date, 'ETD, Ship Date');
  assert.equal(saveRes.data.shipmentColumnConfig.dn, 'DN_NO');
  assert.equal(saveRes.data.shipmentColumnConfig.gpn, 'GPN'); // preserved default
  assert.equal(saveRes.data.orderPacking.a1SheetName, 'MasterA1');

  const getRes = env.get({action: 'getAppConfig'});
  assert.equal(getRes.ok, true);
  assert.equal(getRes.data.shipmentColumnConfig.dn, 'DN_NO');
  assert.equal(getRes.data.orderPacking.planSheetName, 'Plan_New');

  // Super Admin also inherits full admin rights on deleteFamily / deleteVersion
  env.post({
    action: 'createVersion',
    familyId: 'tpl_sp_test',
    version: 1,
    name: 'SP Test',
    changeNote: 'v1',
    schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
  });
  const delRes = env.post({
    action: 'deleteFamily',
    familyId: 'tpl_sp_test',
    token: spToken,
  });
  assert.equal(delRes.ok, true);
});

test('OrderPacking.gs verifyAdminJwt accepts both admin and super_admin tokens, rejects user', () => {
  const opSrc = readText('apps-script/OrderPacking.gs');
  const start = opSrc.indexOf('function verifyAdminJwt(');
  const end = opSrc.indexOf('/**', start);
  const fnSrc = opSrc.slice(start, end);

  const secret = 'shared-secret';
  const toSignedByteArray = (buf) => Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSignedByteArray = (arr) => Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));
  const sandbox = {
    getScriptConfig: () => ({jwtSecret: secret}),
    base64UrlDecodeString: (s) =>
      Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8'),
    base64UrlEncodeBytes: (b) =>
      fromSignedByteArray(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, ''),
    constantTimeEqual: (a, b) => a === b,
    Utilities: {
      computeHmacSha256Signature: (d, s) =>
        toSignedByteArray(crypto.createHmac('sha256', s).update(d, 'utf8').digest()),
    },
    Date, JSON, String, Number, Math,
  };
  vm.createContext(sandbox);
  vm.runInContext(fnSrc, sandbox);

  const now = Math.floor(Date.now() / 1000);
  const spToken = signTestJwt({username: 'v1584553_sp', role: 'super_admin', exp: now + 600}, secret);
  const adminToken = signTestJwt({username: 'a1', role: 'admin', exp: now + 600}, secret);
  const userToken = signTestJwt({username: 'u1', role: 'user', exp: now + 600}, secret);

  assert.equal(sandbox.verifyAdminJwt(spToken).ok, true);
  assert.equal(sandbox.verifyAdminJwt(adminToken).ok, true);
  assert.equal(sandbox.verifyAdminJwt(userToken).error, 'FORBIDDEN_ADMIN_ONLY');
});

test('appRoute supports /settings cleanly on both localhost and Google Apps Script iframe', () => {
  assert.deepEqual(parseRoute('/settings', '', ''), {view: 'settings', opTab: 'plan'});
  assert.deepEqual(parseRoute('/usercodeapppanel', '', '#/settings'), {view: 'settings', opTab: 'plan'});
  assert.deepEqual(parseRoute('/', '?view=settings', ''), {view: 'settings', opTab: 'plan'});
  assert.equal(buildRouteUrl('settings'), '/settings');
  assert.equal(buildRouteHash('settings'), 'settings');
});

test('Centralized appConfig, SettingsPage, Sidebar, App, TemplateModal, and OrderPackingPage enforce super_admin gating', () => {
  const configSrc = readText('src/config/appConfig.js');
  const settingsSrc = readText('src/pages/SettingsPage.jsx');
  const sidebarSrc = readText('src/components/layout/Sidebar.jsx');
  const appSrc = readText('src/App.jsx');
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const opSrc = readText('src/pages/OrderPackingPage.jsx');
  const useAuthSrc = readText('src/hooks/useAuth.js');

  assert.match(configSrc, /VITE_AUTH_WEB_APP_URL/);
  assert.match(configSrc, /VITE_ORDER_PACKING_WEB_APP_URL/);
  assert.match(configSrc, /export function isSuperAdminRole/);
  assert.match(configSrc, /export function isAdminRole/);

  assert.match(useAuthSrc, /const isSuperAdmin = Boolean\(isAuthenticated && isSuperAdminRole\(user\?\.role\)\);/);
  assert.match(useAuthSrc, /const isAdmin = Boolean\(isAuthenticated && isAdminRole\(user\?\.role\)\);/);

  // SettingsPage renders stealth 404 NotFoundView (no URL/API Key/Super Admin hint!) when !isSuperAdmin
  assert.match(settingsSrc, /if \(!isSuperAdmin\) \{\s*return <NotFoundView onBackHome=\{onBackDashboard\} \/>;/);
  const nfSrc = readText('src/components/common/NotFoundView.jsx');
  const headerSrc = readText('src/components/layout/Header.jsx');
  const stCss = readText('src/styles/settings.css');
  assert.match(nfSrc, /404/);
  assert.match(nfSrc, /Không tìm thấy trang/);
  assert.doesNotMatch(nfSrc, /Super Admin|API Key|\/settings/i);
  assert.match(headerSrc, /auth\?\.isSuperAdmin\s*\?\s*'Cài đặt hệ thống'\s*:\s*'Không tìm thấy trang'/);
  assert.match(stCss, /\.nf-code\s*\{/);
  assert.match(stCss, /@keyframes nfFloat/);
  assert.match(stCss, /@media \(prefers-reduced-motion: reduce\)/);
  assert.match(settingsSrc, /handleSaveGlobalShipmentConfig/);
  assert.match(settingsSrc, /auth\.saveAppConfig/);

  // Sidebar hides /settings & Shipment column config from non-super_admin
  assert.match(sidebarSrc, /\{isSuperAdmin && \(\s*<button[\s\S]*?Cài đặt hệ thống/);
  assert.match(sidebarSrc, /\{isSuperAdmin && \(\s*<button[\s\S]*?Cấu hình cột Shipment/);

  // App hydrates _AppConfig on mount & wires SettingsPage + isSuperAdmin prop
  assert.match(appSrc, /activeView === 'settings' \? \(\s*<SettingsPage/);
  assert.match(appSrc, /store\.applyRemoteColumnConfig\(res\.shipmentColumnConfig\)/);
  assert.match(appSrc, /isSuperAdmin=\{Boolean\(auth\.isSuperAdmin\)\}/);

  // TemplateModal & OrderPackingPage deduplicated — no duplicate URL/API Key inputs!
  assert.doesNotMatch(modalSrc, /id="tmWebAppUrl"/);
  assert.doesNotMatch(modalSrc, /id="tmApiKey"/);
  assert.match(modalSrc, /\{isSuperAdmin && onOpenSettings && \([\s\S]*?Cài đặt đồng bộ/);
  assert.doesNotMatch(opSrc, /id="op-gs-url"/);
  assert.doesNotMatch(opSrc, /id="op-gs-key"/);
  assert.match(opSrc, /const openGsModal = \(\) => \{\s*if \(!auth\?\.isSuperAdmin\)/);
  assert.doesNotMatch(opSrc, /V1584553_SP/);
  assert.equal((opSrc.match(/\{auth\?\.isSuperAdmin && \(\s*<button[\s\S]*?onClick=\{openGsModal\}/g) || []).length, 1);
  assert.match(opSrc, /Mở Cài đặt hệ thống/);
});
