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

function createCodeGsEnv() {
  const code = readText('apps-script/Code.gs');
  const props = new Map([['JWT_SECRET', 'test-ver-num-secret']]);
  const sheetMap = new Map([
    [
      'Template_Families',
      makeMockSheet('Template_Families', [
        ['family_id', 'name', 'match_keywords', 'active_version_id', 'latest_version', 'updated_at'],
      ]),
    ],
    [
      'Template_Versions',
      makeMockSheet('Template_Versions', [
        ['version_id', 'family_id', 'version', 'source_type', 'change_note', 'schema_json', 'raw_file_url', 'created_by', 'created_by_email', 'created_at'],
      ]),
    ],
    [
      'Users',
      makeMockSheet('Users', [
        ['user_id', 'username', 'password_hash', 'display_name', 'role', 'status', 'created_at', 'updated_at', 'last_login_at'],
      ]),
    ],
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

  const sandbox = {
    console, Date, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error,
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
    Utilities: {getUuid: () => crypto.randomUUID()},
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: (text) => ({text, setMimeType: () => ({getContent: () => text})}),
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, {filename: 'Code.gs'});
  return {
    post: (body) =>
      JSON.parse(sandbox.doPost({postData: {contents: JSON.stringify(body)}}).getContent()),
  };
}

test('Code.gs createVersion respects requested version floor when local v1 was unsynced (no duplicate v1)', () => {
  const env = createCodeGsEnv();

  // Family doesn't exist on Sheets yet (local v1 was pending/offline), user saves v2
  const res = env.post({
    action: 'createVersion',
    familyId: 'tpl_offline',
    versionId: 'ver_2',
    version: 2,
    name: 'Kuehne+Nagel',
    changeNote: 'Upload Excel v2',
    schema: {columns: [{key: 'no', label: 'STT', width: 100}]},
  });

  assert.equal(res.ok, true);
  assert.equal(res.data.version.version, 2);
  assert.equal(res.data.family.latestVersion, 2);
});

test('Code.gs createVersion prevents collisions when two users concurrently save version 2', () => {
  const env = createCodeGsEnv();

  const r1 = env.post({
    action: 'createVersion',
    familyId: 'tpl_shared',
    version: 1,
    name: 'KN',
    changeNote: 'v1',
    schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
  });
  assert.equal(r1.data.version.version, 1);

  const userA = env.post({
    action: 'createVersion',
    familyId: 'tpl_shared',
    version: 2,
    name: 'KN',
    changeNote: 'User A edit',
    schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
  });
  const userB = env.post({
    action: 'createVersion',
    familyId: 'tpl_shared',
    version: 2,
    name: 'KN',
    changeNote: 'User B edit',
    schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
  });

  assert.equal(userA.data.version.version, 2);
  assert.equal(userB.data.version.version, 3);
  assert.equal(userB.data.family.latestVersion, 3);
});

test('Code.gs createVersion safely ignores missing, zero, negative, non-numeric, and floors float version values', () => {
  const env = createCodeGsEnv();

  for (const bad of [undefined, null, 0, -5, 'abc', NaN]) {
    const res = env.post({
      action: 'createVersion',
      familyId: `tpl_bad_${String(bad)}`,
      version: bad,
      name: 'Test',
      changeNote: 'init',
      schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
    });
    assert.equal(res.ok, true);
    assert.equal(res.data.version.version, 1);
  }

  const floatRes = env.post({
    action: 'createVersion',
    familyId: 'tpl_float',
    version: 2.9,
    name: 'Float',
    changeNote: 'float test',
    schema: {columns: [{key: 'no', label: 'No.', width: 100}]},
  });
  assert.equal(floatRes.data.version.version, 2);
});

test('useTemplateManager forwards optimistic version number on createFamilyWithVersion, duplicateFamily, and saveNewVersion', () => {
  const hookSrc = readText('src/hooks/useTemplateManager.js');

  const createBlock = hookSrc.slice(
    hookSrc.indexOf('const createFamilyWithVersion = useCallback('),
    hookSrc.indexOf('const duplicateFamily = useCallback('),
  );
  const dupBlock = hookSrc.slice(
    hookSrc.indexOf('const duplicateFamily = useCallback('),
    hookSrc.indexOf('const removeFamily = useCallback('),
  );
  const saveBlock = hookSrc.slice(
    hookSrc.indexOf('const saveNewVersion = useCallback('),
    hookSrc.indexOf('// Flow 3: Real Excel template parser'),
  );

  assert.match(createBlock, /templateSync\.createVersion\([\s\S]*?version:\s*1,/);
  assert.match(dupBlock, /templateSync\.createVersion\([\s\S]*?version:\s*1,/);
  assert.match(saveBlock, /templateSync\.createVersion\([\s\S]*?version:\s*nextVersion,/);
});
