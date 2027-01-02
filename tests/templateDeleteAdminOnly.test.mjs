import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';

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

function createCodeGsEnv({
  jwtSecret = 'test-super-secret-jwt-key-123456',
  apiKey = '',
  familiesRows = [],
  versionsRows = [],
  usersRows = [],
} = {}) {
  const code = readText('apps-script/Code.gs');
  const props = new Map([
    ['JWT_SECRET', jwtSecret],
    ...(apiKey ? [['API_KEY', apiKey]] : []),
  ]);

  const familyHeader = [
    'family_id',
    'name',
    'match_keywords',
    'active_version_id',
    'latest_version',
    'updated_at',
  ];
  const versionHeader = [
    'version_id',
    'family_id',
    'version',
    'source_type',
    'change_note',
    'schema_json',
    'raw_file_url',
    'created_by',
    'created_by_email',
    'created_at',
  ];
  const userHeader = [
    'user_id',
    'username',
    'password_hash',
    'display_name',
    'role',
    'status',
    'created_at',
    'updated_at',
    'last_login_at',
  ];

  const sheetMap = new Map([
    ['Template_Families', makeMockSheet('Template_Families', [familyHeader, ...familiesRows])],
    ['Template_Versions', makeMockSheet('Template_Versions', [versionHeader, ...versionsRows])],
    ['Users', makeMockSheet('Users', [userHeader, ...usersRows])],
  ]);

  const ss = {
    getName: () => 'SHIPPING[G]',
    getSheetByName: (n) => sheetMap.get(n) || null,
    insertSheet: (n) => {
      const s = makeMockSheet(n, []);
      sheetMap.set(n, s);
      return s;
    },
  };

  const toSignedByteArray = (buf) =>
    Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSignedByteArray = (arr) =>
    Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));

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
    Buffer,
    Logger: {log: () => {}},
    SpreadsheetApp: {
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
      getScriptLock: () => ({
        waitLock: () => {},
        tryLock: () => true,
        releaseLock: () => {},
      }),
    },
    Session: {
      getActiveUser: () => ({getEmail: () => ''}),
    },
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
        fromSignedByteArray(bytes)
          .toString('base64')
          .replace(/\+/g, '-')
          .replace(/\//g, '_'),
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
      createTextOutput: (text) => ({
        text,
        setMimeType: () => ({
          getContent: () => text,
        }),
      }),
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, {filename: 'Code.gs'});

  const post = (body) => {
    const out = sandbox.doPost({postData: {contents: JSON.stringify(body)}});
    return JSON.parse(out.getContent());
  };
  const get = (params = {}) => {
    const out = sandbox.doGet({parameter: params});
    return JSON.parse(out.getContent());
  };

  return {sandbox, post, get, sheetMap, jwtSecret};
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

function makeSeedData() {
  const nowIso = '2027-01-02T09:00:00.000Z';
  return {
    familiesRows: [
      ['dhl', 'DHL Express', 'dhl', 'ver_dhl_1', 1, nowIso],
      ['tpl_custom', 'DGF Custom', 'dgf', 'ver_dgf_2', 2, nowIso],
    ],
    versionsRows: [
      ['ver_dhl_1', 'dhl', 1, 'default', 'Init', '{"columns":[{"key":"no"}]}', '', 'System', '', nowIso],
      ['ver_dgf_1', 'tpl_custom', 1, 'manual_edit', 'v1', '{"columns":[{"key":"no"}]}', '', 'Guest', '', nowIso],
      ['ver_dgf_2', 'tpl_custom', 2, 'manual_edit', 'v2', '{"columns":[{"key":"no"}]}', '', 'Guest', '', nowIso],
    ],
    usersRows: [
      ['usr_admin', 'admin1', 'salt:hash', 'Admin One', 'admin', 'active', nowIso, nowIso, ''],
      ['usr_user', 'staff1', 'salt:hash', 'Staff One', 'user', 'active', nowIso, nowIso, ''],
      ['usr_disabled', 'oldadmin', 'salt:hash', 'Disabled Admin', 'admin', 'disabled', nowIso, nowIso, ''],
    ],
  };
}

function loadTemplateSyncWithMockFetch(mockFetch) {
  const src = readText('src/services/templateSync.js')
    .replace(/import\s+\{[\s\S]*?\}\s+from\s+'\.\.\/utils\/fetchWithTimeout';/, '')
    .replace(/\bexport\s+function\b/g, 'function');

  const sandbox = {
    URL,
    Uint8Array,
    String,
    JSON,
    Error,
    window: {btoa: (s) => Buffer.from(s, 'binary').toString('base64')},
    REQUEST_TIMEOUT_MS: 60000,
    fetchWithTimeout: mockFetch,
    isTimeoutError: () => false,
  };
  vm.createContext(sandbox);
  vm.runInContext(
    `${src}\n;globalThis.__exports = { deleteFamily, mapErrorCode };`,
    sandbox,
    {filename: 'templateSync.js'},
  );
  return sandbox.__exports;
}

// ==================== BACKEND (Code.gs) TESTS ====================

test('Code.gs deleteFamily rejects missing, malformed, tampered, and expired tokens without deleting rows', () => {
  const env = createCodeGsEnv(makeSeedData());
  const nowSec = Math.floor(Date.now() / 1000);

  // 1. Missing token
  assert.deepEqual(env.post({action: 'deleteFamily', familyId: 'tpl_custom'}), {
    ok: false,
    error: 'AUTH_REQUIRED',
  });

  // 2. Empty/whitespace token
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: '   '}),
    {ok: false, error: 'AUTH_REQUIRED'},
  );

  // 3. Malformed token
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: 'not.a.valid.jwt'}),
    {ok: false, error: 'TOKEN_INVALID'},
  );

  // 4. Tampered signature / wrong secret
  const wrongSecretToken = signTestJwt(
    {username: 'admin1', role: 'admin', exp: nowSec + 600},
    'wrong-secret',
  );
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: wrongSecretToken}),
    {ok: false, error: 'TOKEN_INVALID'},
  );

  // 5. Expired token
  const expiredToken = signTestJwt(
    {username: 'admin1', role: 'admin', exp: nowSec - 10},
    env.jwtSecret,
  );
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: expiredToken}),
    {ok: false, error: 'TOKEN_EXPIRED'},
  );

  // Rows remain untouched
  assert.equal(env.sheetMap.get('Template_Families').getLastRow(), 3);
  assert.equal(env.sheetMap.get('Template_Versions').getLastRow(), 4);
});

test('Code.gs deleteFamily rejects active user role, disabled admin, and nonexistent user (even with forged admin claim)', () => {
  const env = createCodeGsEnv(makeSeedData());
  const nowSec = Math.floor(Date.now() / 1000);

  // Regular user token (even if client tampers claim check, server reads live role from Users sheet)
  const userToken = signTestJwt(
    {username: 'staff1', role: 'user', exp: nowSec + 600},
    env.jwtSecret,
  );
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: userToken}),
    {ok: false, error: 'FORBIDDEN_ADMIN_ONLY'},
  );

  const spoofedRoleToken = signTestJwt(
    {username: 'staff1', role: 'admin', exp: nowSec + 600},
    env.jwtSecret,
  );
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: spoofedRoleToken}),
    {ok: false, error: 'FORBIDDEN_ADMIN_ONLY'},
  );

  // Disabled admin
  const disabledAdminToken = signTestJwt(
    {username: 'oldadmin', role: 'admin', exp: nowSec + 600},
    env.jwtSecret,
  );
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: disabledAdminToken}),
    {ok: false, error: 'USER_DISABLED_OR_NOT_FOUND'},
  );

  // Nonexistent username
  const ghostToken = signTestJwt(
    {username: 'ghost_admin', role: 'admin', exp: nowSec + 600},
    env.jwtSecret,
  );
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: ghostToken}),
    {ok: false, error: 'USER_DISABLED_OR_NOT_FOUND'},
  );

  // No data deleted
  assert.equal(env.sheetMap.get('Template_Families').getLastRow(), 3);
  assert.equal(env.sheetMap.get('Template_Versions').getLastRow(), 4);
});

test('Code.gs deleteFamily allows valid active admin token and deletes only target family & its versions', () => {
  const env = createCodeGsEnv(makeSeedData());
  const nowSec = Math.floor(Date.now() / 1000);
  const adminToken = signTestJwt(
    {username: 'admin1', role: 'admin', exp: nowSec + 600},
    env.jwtSecret,
  );

  // Missing familyId
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: '   ', token: adminToken}),
    {ok: false, error: 'MISSING_FAMILY_ID'},
  );

  // Nonexistent familyId
  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'does_not_exist', token: adminToken}),
    {ok: false, error: 'FAMILY_NOT_FOUND'},
  );

  // Delete tpl_custom (has 2 versions)
  const res = env.post({
    action: 'deleteFamily',
    familyId: 'tpl_custom',
    token: adminToken,
  });
  assert.equal(res.ok, true);
  assert.equal(res.data.familyId, 'tpl_custom');
  assert.equal(res.data.deletedFamilies, 1);
  assert.equal(res.data.deletedVersions, 2);

  // Only dhl & ver_dhl_1 remain
  const famRows = env.sheetMap.get('Template_Families')._data;
  const verRows = env.sheetMap.get('Template_Versions')._data;
  assert.equal(famRows.length, 2);
  assert.equal(famRows[1][0], 'dhl');
  assert.equal(verRows.length, 2);
  assert.equal(verRows[1][0], 'ver_dhl_1');
});

test('Code.gs still enforces API_KEY alongside Admin JWT on deleteFamily', () => {
  const env = createCodeGsEnv({...makeSeedData(), apiKey: 'secret-api-key'});
  const nowSec = Math.floor(Date.now() / 1000);
  const adminToken = signTestJwt(
    {username: 'admin1', role: 'admin', exp: nowSec + 600},
    env.jwtSecret,
  );

  assert.deepEqual(
    env.post({action: 'deleteFamily', familyId: 'tpl_custom', token: adminToken}),
    {ok: false, error: 'UNAUTHORIZED'},
  );

  const res = env.post({
    action: 'deleteFamily',
    familyId: 'tpl_custom',
    apiKey: 'secret-api-key',
    token: adminToken,
  });
  assert.equal(res.ok, true);
  assert.equal(res.data.deletedFamilies, 1);
});

test('Code.gs keeps listAll and createVersion open for non-logged-in users (use, duplicate, create, customize)', () => {
  const env = createCodeGsEnv(makeSeedData());

  const listRes = env.get({action: 'listAll'});
  assert.equal(listRes.ok, true);
  assert.equal(listRes.data.families.length, 2);

  const createRes = env.post({
    action: 'createVersion',
    familyId: 'tpl_guest_copy',
    name: 'DHL Express (Bản sao)',
    matchKeywords: ['dhl custom'],
    sourceType: 'manual_edit',
    changeNote: 'Nhân bản bởi người dùng không đăng nhập',
    createdBy: 'Guest',
    schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
  });
  assert.equal(createRes.ok, true);
  assert.equal(createRes.data.family.familyId, 'tpl_guest_copy');
  assert.equal(createRes.data.version.version, 1);
});

test('Users sheet headers remain unchanged (no email column added)', () => {
  const env = createCodeGsEnv(makeSeedData());
  const headers = env.sheetMap.get('Users')._data[0];
  assert.equal(headers.includes('email'), false);
  assert.deepEqual(headers, [
    'user_id',
    'username',
    'password_hash',
    'display_name',
    'role',
    'status',
    'created_at',
    'updated_at',
    'last_login_at',
  ]);
});

// ==================== FRONTEND SYNC CLIENT TESTS ====================

test('templateSync.deleteFamily forwards trimmed token when provided and omits it when empty', async () => {
  const captured = [];
  const {deleteFamily} = loadTemplateSyncWithMockFetch(async (_url, init) => {
    captured.push(JSON.parse(init.body));
    return {
      ok: true,
      json: async () => ({ok: true, data: {deletedFamilies: 1}}),
    };
  });

  await deleteFamily('https://script.google.com/macros/s/test/exec', 'k1', 'tpl_1', '  jwt-abc  ');
  await deleteFamily('https://script.google.com/macros/s/test/exec', 'k1', 'tpl_2', '   ');
  await deleteFamily('https://script.google.com/macros/s/test/exec', '', 'tpl_3');

  assert.deepEqual(captured[0], {
    action: 'deleteFamily',
    familyId: 'tpl_1',
    token: 'jwt-abc',
    apiKey: 'k1',
  });
  assert.equal('token' in captured[1], false);
  assert.equal('token' in captured[2], false);
});

test('templateSync.mapErrorCode translates auth error codes to clear Vietnamese messages', async () => {
  const {mapErrorCode, deleteFamily} = loadTemplateSyncWithMockFetch(async () => ({
    ok: true,
    json: async () => ({ok: false, error: 'FORBIDDEN_ADMIN_ONLY'}),
  }));

  assert.match(mapErrorCode('FORBIDDEN_ADMIN_ONLY'), /Admin.*xóa mẫu/i);
  assert.match(mapErrorCode('AUTH_REQUIRED'), /đăng nhập.*Admin/i);
  assert.match(mapErrorCode('TOKEN_EXPIRED'), /hết hạn/i);
  assert.match(mapErrorCode('TOKEN_INVALID'), /không hợp lệ/i);
  assert.match(mapErrorCode('USER_DISABLED_OR_NOT_FOUND'), /khóa|không tồn tại/i);

  await assert.rejects(
    () => deleteFamily('https://script.google.com/macros/s/test/exec', '', 'tpl_1', 'bad'),
    /Chỉ tài khoản Admin mới có quyền xóa mẫu biên bản/,
  );
});

// ==================== HOOK & UI CONTRACT TESTS ====================

test('useTemplateManager.removeFamily blocks non-admin and missing token before deleting locally or remotely, and forwards auth.token', () => {
  const hookSrc = readText('src/hooks/useTemplateManager.js');
  const start = hookSrc.indexOf('const removeFamily = useCallback(');
  const end = hookSrc.indexOf('// Flow 2: Save manual edit');
  assert.ok(start !== -1 && end > start, 'Could not locate removeFamily');
  const block = hookSrc.slice(start, end);

  const guardIdx = block.indexOf('if (!auth?.isAdmin || !auth?.token)');
  const storageDelIdx = block.indexOf('templateStorage.deleteFamily(');
  const syncDelIdx = block.indexOf('templateSync.deleteFamily(');
  assert.ok(guardIdx !== -1, 'Expected auth?.isAdmin && auth?.token guard');
  assert.ok(guardIdx < storageDelIdx, 'Guard must run before local delete');
  assert.ok(guardIdx < syncDelIdx, 'Guard must run before remote delete');
  assert.match(
    block,
    /templateSync\.deleteFamily\(\s*cfg\.webAppUrl,\s*cfg\.apiKey,\s*familyId,\s*auth\.token,\s*\)/,
  );
  assert.match(block, /auth\?\.isAdmin,\s*auth\?\.token,/);

  // createFamily, duplicateFamily, saveNewVersion must NOT block guest/non-admin users
  const createBlock = hookSrc.slice(
    hookSrc.indexOf('const createFamily = useCallback('),
    hookSrc.indexOf('const duplicateFamily = useCallback('),
  );
  const dupBlock = hookSrc.slice(
    hookSrc.indexOf('const duplicateFamily = useCallback('),
    start,
  );
  assert.doesNotMatch(createBlock, /auth\?\.isAdmin/);
  assert.doesNotMatch(dupBlock, /auth\?\.isAdmin/);
});

test('TemplateModal gates delete button and sync tab by isAdmin while keeping create, duplicate, and editor open to all users', () => {
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const appSrc = readText('src/App.jsx');

  // App passes auth.isAdmin to TemplateModal
  assert.match(appSrc, /isAdmin=\{Boolean\(auth\.isAdmin\)\}/);

  // Delete button gated by isAdmin && families.length > 1
  assert.match(
    modalSrc,
    /\{isAdmin && families\.length > 1 && \(\s*<button[\s\S]*?title=\{`Xóa mẫu \$\{family\.name\}`\}/,
  );

  // Sync tab stays gated by isAdmin and auto-falls back when session expires
  assert.match(
    modalSrc,
    /\{isAdmin && \(\s*<button[\s\S]*?Đồng bộ Google Sheets &amp; Sao lưu/,
  );
  assert.match(
    modalSrc,
    /if \(!isAdmin && activeTab === 'sync'\)\s*\{\s*setActiveTab\('editor'\);/,
  );

  // Create & Duplicate stay unconditionally visible
  const createBtnIdx = modalSrc.indexOf('Thêm mẫu mới');
  const dupBtnIdx = modalSrc.indexOf('Nhân bản');
  assert.ok(createBtnIdx !== -1 && dupBtnIdx !== -1);
  const beforeCreate = modalSrc.slice(Math.max(0, createBtnIdx - 280), createBtnIdx);
  const beforeDup = modalSrc.slice(Math.max(0, dupBtnIdx - 280), dupBtnIdx);
  assert.doesNotMatch(beforeCreate, /isAdmin\s*&&/);
  assert.doesNotMatch(beforeDup, /isAdmin\s*&&/);
});
