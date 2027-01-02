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
  jwtSecret = 'test-version-delete-secret-987654',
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

  const toSignedByteArray = (buf) => Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSignedByteArray = (arr) => Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));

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
        setMimeType: () => ({getContent: () => text}),
      }),
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, {filename: 'Code.gs'});

  const post = (body) =>
    JSON.parse(sandbox.doPost({postData: {contents: JSON.stringify(body)}}).getContent());

  return {post, sheetMap, jwtSecret};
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
  return {
    familiesRows: [
      ['dhl', 'DHL Express', 'dhl', 'ver_dhl_3', 3, '2027-01-02T09:00:00.000Z'],
      ['dsv', 'DSV', 'dsv', 'ver_dsv_1', 1, '2027-01-02T08:00:00.000Z'],
    ],
    versionsRows: [
      ['ver_dhl_1', 'dhl', 1, 'default', 'v1', '{}', '', 'System', '', '2027-01-01T01:00:00.000Z'],
      ['ver_dhl_2', 'dhl', 2, 'manual_edit', 'v2', '{}', '', 'Admin', '', '2027-01-02T05:00:00.000Z'],
      ['ver_dhl_3', 'dhl', 3, 'manual_edit', 'v3', '{}', '', 'Admin', '', '2027-01-02T09:00:00.000Z'],
      ['ver_dsv_1', 'dsv', 1, 'default', 'only v1', '{}', '', 'System', '', '2027-01-01T01:00:00.000Z'],
    ],
    usersRows: [
      ['usr_a', 'admin1', 's:h', 'Admin One', 'admin', 'active', '2027-01-01', '2027-01-01', ''],
      ['usr_u', 'staff1', 's:h', 'Staff One', 'user', 'active', '2027-01-01', '2027-01-01', ''],
      ['usr_d', 'offadmin', 's:h', 'Off Admin', 'admin', 'disabled', '2027-01-01', '2027-01-01', ''],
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
    `${src}\n;globalThis.__exports = { deleteVersion, mapErrorCode };`,
    sandbox,
    {filename: 'templateSync.js'},
  );
  return sandbox.__exports;
}

// ==================== BACKEND (Code.gs) TESTS ====================

test('Code.gs deleteVersion rejects unauthenticated, invalid, expired, non-admin, and disabled admin tokens', () => {
  const env = createCodeGsEnv(makeSeedData());
  const nowSec = Math.floor(Date.now() / 1000);

  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_2'}),
    {ok: false, error: 'AUTH_REQUIRED'},
  );
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_2', token: 'bad'}),
    {ok: false, error: 'TOKEN_INVALID'},
  );
  const expired = signTestJwt({username: 'admin1', role: 'admin', exp: nowSec - 5}, env.jwtSecret);
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_2', token: expired}),
    {ok: false, error: 'TOKEN_EXPIRED'},
  );
  const staff = signTestJwt({username: 'staff1', role: 'user', exp: nowSec + 600}, env.jwtSecret);
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_2', token: staff}),
    {ok: false, error: 'FORBIDDEN_ADMIN_ONLY'},
  );
  const disabled = signTestJwt({username: 'offadmin', role: 'admin', exp: nowSec + 600}, env.jwtSecret);
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_2', token: disabled}),
    {ok: false, error: 'USER_DISABLED_OR_NOT_FOUND'},
  );

  // All 4 versions untouched
  assert.equal(env.sheetMap.get('Template_Versions').getLastRow(), 5);
});

test('Code.gs deleteVersion validates inputs, wrong family-version pair, and blocks deleting the last remaining version', () => {
  const env = createCodeGsEnv(makeSeedData());
  const admin = signTestJwt(
    {username: 'admin1', role: 'admin', exp: Math.floor(Date.now() / 1000) + 600},
    env.jwtSecret,
  );

  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: '', versionId: 'ver_dhl_2', token: admin}),
    {ok: false, error: 'MISSING_FIELDS'},
  );
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: ' ', token: admin}),
    {ok: false, error: 'MISSING_FIELDS'},
  );
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'no_such_fam', versionId: 'ver_dhl_2', token: admin}),
    {ok: false, error: 'FAMILY_NOT_FOUND'},
  );
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_missing', token: admin}),
    {ok: false, error: 'VERSION_NOT_FOUND'},
  );
  // Cross-family mismatch rejected
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dsv_1', token: admin}),
    {ok: false, error: 'VERSION_NOT_FOUND'},
  );
  // Cannot delete DSV's only version
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dsv', versionId: 'ver_dsv_1', token: admin}),
    {ok: false, error: 'CANNOT_DELETE_LAST_VERSION'},
  );
  assert.equal(env.sheetMap.get('Template_Versions').getLastRow(), 5);
});

test('Code.gs deleteVersion deletes middle/older version cleanly and preserves active & latest version', () => {
  const env = createCodeGsEnv(makeSeedData());
  const admin = signTestJwt(
    {username: 'admin1', role: 'admin', exp: Math.floor(Date.now() / 1000) + 600},
    env.jwtSecret,
  );

  const res = env.post({
    action: 'deleteVersion',
    familyId: 'dhl',
    versionId: 'ver_dhl_2',
    token: admin,
  });
  assert.equal(res.ok, true);
  assert.equal(res.data.deletedVersionId, 'ver_dhl_2');
  assert.equal(res.data.deletedVersionNumber, 2);
  assert.equal(res.data.activeVersionId, 'ver_dhl_3');
  assert.equal(res.data.latestVersion, 3);

  const famRow = env.sheetMap.get('Template_Families')._data[1];
  assert.equal(famRow[3], 'ver_dhl_3');
  assert.equal(famRow[4], 3);

  const remainingIds = env.sheetMap.get('Template_Versions')._data.slice(1).map((r) => r[0]);
  assert.deepEqual(remainingIds, ['ver_dhl_1', 'ver_dhl_3', 'ver_dsv_1']);
});

test('Code.gs deleteVersion auto-rolls back activeVersionId & latestVersion when deleting active latest version', () => {
  const env = createCodeGsEnv(makeSeedData());
  const admin = signTestJwt(
    {username: 'admin1', role: 'admin', exp: Math.floor(Date.now() / 1000) + 600},
    env.jwtSecret,
  );

  // Delete active v3 -> auto-rollback to v2 (latest=2)
  const r1 = env.post({
    action: 'deleteVersion',
    familyId: 'dhl',
    versionId: 'ver_dhl_3',
    token: admin,
  });
  assert.equal(r1.ok, true);
  assert.equal(r1.data.activeVersionId, 'ver_dhl_2');
  assert.equal(r1.data.latestVersion, 2);

  // Delete active v2 -> auto-rollback to v1 (latest=1)
  const r2 = env.post({
    action: 'deleteVersion',
    familyId: 'dhl',
    versionId: 'ver_dhl_2',
    token: admin,
  });
  assert.equal(r2.ok, true);
  assert.equal(r2.data.activeVersionId, 'ver_dhl_1');
  assert.equal(r2.data.latestVersion, 1);

  // Attempting to delete last remaining v1 must fail
  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_1', token: admin}),
    {ok: false, error: 'CANNOT_DELETE_LAST_VERSION'},
  );

  // Family row reflects v1, and DSV is untouched
  const famRows = env.sheetMap.get('Template_Families')._data;
  assert.equal(famRows[1][3], 'ver_dhl_1');
  assert.equal(famRows[1][4], 1);
  assert.equal(famRows[2][0], 'dsv');
  assert.equal(famRows[2][3], 'ver_dsv_1');
});

test('Code.gs deleteVersion enforces API_KEY alongside Admin JWT', () => {
  const env = createCodeGsEnv({...makeSeedData(), apiKey: 'k-secret'});
  const admin = signTestJwt(
    {username: 'admin1', role: 'admin', exp: Math.floor(Date.now() / 1000) + 600},
    env.jwtSecret,
  );

  assert.deepEqual(
    env.post({action: 'deleteVersion', familyId: 'dhl', versionId: 'ver_dhl_2', token: admin}),
    {ok: false, error: 'UNAUTHORIZED'},
  );
  const okRes = env.post({
    action: 'deleteVersion',
    familyId: 'dhl',
    versionId: 'ver_dhl_2',
    apiKey: 'k-secret',
    token: admin,
  });
  assert.equal(okRes.ok, true);
  assert.equal(okRes.data.deletedVersionId, 'ver_dhl_2');
});

// ==================== FRONTEND SYNC, HOOK & UI TESTS ====================

test('templateSync.deleteVersion forwards trimmed token and maps CANNOT_DELETE_LAST_VERSION', async () => {
  const captured = [];
  const {deleteVersion, mapErrorCode} = loadTemplateSyncWithMockFetch(async (_url, init) => {
    captured.push(JSON.parse(init.body));
    return {ok: true, json: async () => ({ok: true, data: {deletedVersionId: 'ver_2'}})};
  });

  await deleteVersion('https://script.google.com/macros/s/test/exec', 'api-k', 'dhl', 'ver_2', '  jwt-1  ');
  await deleteVersion('https://script.google.com/macros/s/test/exec', '', 'dhl', 'ver_2', '');

  assert.deepEqual(captured[0], {
    action: 'deleteVersion',
    familyId: 'dhl',
    versionId: 'ver_2',
    token: 'jwt-1',
    apiKey: 'api-k',
  });
  assert.equal('token' in captured[1], false);
  assert.match(mapErrorCode('CANNOT_DELETE_LAST_VERSION'), /duy nhất còn lại/);
});

test('useTemplateManager.removeVersion enforces Admin guard, last-version guard, rollback & exports removeVersion', () => {
  const hookSrc = readText('src/hooks/useTemplateManager.js');
  const start = hookSrc.indexOf('const removeVersion = useCallback(');
  const end = hookSrc.indexOf('// Flow 2: Save manual edit');
  assert.ok(start !== -1 && end > start, 'Could not locate removeVersion');
  const block = hookSrc.slice(start, end);

  const guardIdx = block.indexOf('if (!auth?.isAdmin || !auth?.token)');
  const lastGuardIdx = block.indexOf('if (familyVers.length <= 1)');
  const storageDelIdx = block.indexOf('templateStorage.deleteVersion(versionId)');
  const syncDelIdx = block.indexOf('templateSync.deleteVersion(');

  assert.ok(guardIdx !== -1 && guardIdx < storageDelIdx);
  assert.ok(lastGuardIdx !== -1 && lastGuardIdx < storageDelIdx);
  assert.ok(syncDelIdx > storageDelIdx);
  assert.match(block, /setBlankPreviewVersionByFamily/);
  assert.match(block, /auth\.token/);
  assert.match(hookSrc, /return\s*\{[\s\S]*?\bremoveVersion,/);
});

test('TemplateModal History tab gates delete version button by isAdmin && familyVersions.length > 1 with danger confirm', () => {
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const cssSrc = readText('src/styles/template-manager.css');

  assert.match(modalSrc, /removeVersion,/);
  assert.match(
    modalSrc,
    /\{isAdmin && familyVersions\.length > 1 && \(\s*<button[\s\S]*?tm-version-delete-btn[\s\S]*?title=\{`Xóa phiên bản v\$\{ver\.version\}`\}/,
  );
  assert.match(modalSrc, /title:\s*'Xóa phiên bản mẫu'/);
  assert.match(modalSrc, /Bản này đang được sử dụng — hệ thống sẽ tự chuyển về v/);
  assert.match(modalSrc, /await removeVersion\(\s*selectedFamily\.familyId,\s*ver\.versionId,/);
  // Restore button stays open for all users
  assert.match(modalSrc, /\{!isActive && \(\s*<button[\s\S]*?Dùng lại bản này/);
  assert.match(cssSrc, /\.tm-version-actions\s*\{/);
  assert.match(cssSrc, /\.tm-version-delete-btn\s*\{/);
});
