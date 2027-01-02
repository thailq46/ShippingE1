import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {
  generateTemplateFamilyId,
  generateTemplateVersionId,
  generateUuid,
} from '../src/utils/uuid.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

const UUID_V4_RE =
  /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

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

function loadCodeGs({sheets = {}, activeEmail = ''} = {}) {
  const code = readText('apps-script/Code.gs');
  const sheetMap = new Map(Object.entries(sheets));
  const props = new Map();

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
      getActiveUser: () => ({getEmail: () => activeEmail}),
    },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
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
  vm.runInContext(code, sandbox);

  const callGet = (params) => {
    const out = sandbox.doGet({parameter: params});
    return JSON.parse(out.getContent());
  };
  const callPost = (body) => {
    const out = sandbox.doPost({postData: {contents: JSON.stringify(body)}});
    return JSON.parse(out.getContent());
  };

  return {callGet, callPost, sheetMap};
}

/* ============================================================================
 * 1. UUID GENERATION
 * ========================================================================== */

test('uuid.js generates valid unique UUID v4 IDs & works without crypto.randomUUID', () => {
  const seen = new Set();
  for (let i = 0; i < 1000; i += 1) {
    const id = generateUuid();
    assert.match(id, UUID_V4_RE);
    assert.equal(seen.has(id), false);
    seen.add(id);
  }
  assert.match(generateTemplateFamilyId(), /^tpl_[0-9a-f-]{36}$/);
  assert.match(generateTemplateVersionId(), /^ver_[0-9a-f-]{36}$/);

  // Fallback when crypto.randomUUID is unavailable
  const origCrypto = globalThis.crypto;
  Object.defineProperty(globalThis, 'crypto', {
    value: {getRandomValues: (arr) => crypto.getRandomValues(arr)},
    configurable: true,
  });
  try {
    assert.match(generateUuid(), UUID_V4_RE);
  } finally {
    Object.defineProperty(globalThis, 'crypto', {
      value: origCrypto,
      configurable: true,
    });
  }
});

/* ============================================================================
 * 2. APPS SCRIPT MIGRATION, UUID COLLISION GUARD & GOOGLE EMAIL
 * ========================================================================== */

test('Code.gs safely migrates legacy Template_Versions (appends created_by_email at col J without shifting rows)', () => {
  const legacyFamilies = makeMockSheet('Template_Families', [
    ['family_id', 'name', 'match_keywords', 'active_version_id', 'latest_version', 'updated_at'],
    ['dgf', 'DGF', 'dgf', 'dgf_v1', 1, '2026-12-28T22:03:44.215Z'],
  ]);
  // Legacy 9-col layout (created_at at col I, NO created_by_email yet!)
  const legacyVersions = makeMockSheet('Template_Versions', [
    ['version_id', 'family_id', 'version', 'source_type', 'change_note', 'schema_json', 'raw_file_url', 'created_by', 'created_at'],
    ['dgf_v1', 'dgf', 1, 'default', 'Init', '{"columns":[]}', '', 'System', '2026-12-28T22:03:44.215Z'],
  ]);

  const {callGet, callPost, sheetMap} = loadCodeGs({
    sheets: {Template_Families: legacyFamilies, Template_Versions: legacyVersions},
    activeEmail: 'thai.le@fushan.com',
  });

  const ping = callGet({action: 'ping'});
  assert.equal(ping.ok, true);
  assert.equal(ping.data.callerEmail, 'thai.le@fushan.com');

  // Column J must be appended with created_by_email while col I stays created_at
  const hdrs = sheetMap.get('Template_Versions')._data[0];
  assert.equal(hdrs[8], 'created_at');
  assert.equal(hdrs[9], 'created_by_email');

  // Existing row stays completely intact
  const listBefore = callGet({action: 'listAll'});
  assert.equal(listBefore.data.versions[0].createdAt, '2026-12-28T22:03:44.215Z');
  assert.equal(listBefore.data.versions[0].createdByEmail, '');

  // New version writes created_at to col I AND created_by_email to col J automatically!
  const created = callPost({
    action: 'createVersion',
    familyId: 'dgf',
    versionId: 'ver_custom-uuid-1',
    name: 'DGF',
    schema: {columns: [{key: 'no', label: 'No.'}]},
    changeNote: 'Update',
    createdBy: 'Thai',
  });
  assert.equal(created.ok, true);
  assert.equal(created.data.version.versionId, 'ver_custom-uuid-1');
  assert.equal(created.data.version.createdByEmail, 'thai.le@fushan.com');

  const rawRow = sheetMap.get('Template_Versions')._data[2];
  assert.match(rawRow[8], /^\d{4}-\d{2}-\d{2}T/); // col I = created_at
  assert.equal(rawRow[9], 'thai.le@fushan.com'); // col J = created_by_email
});

test('Code.gs handles concurrent UUID duplicates & empty Session email fallback', () => {
  const {callPost, callGet} = loadCodeGs({activeEmail: ''});

  // Two users create templates simultaneously with same name but distinct UUID familyIds
  const r1 = callPost({
    action: 'createVersion',
    familyId: 'tpl_aaa',
    versionId: 'ver_111',
    name: 'DGF (Bản sao)',
    schema: {columns: []},
    createdBy: 'User A',
    createdByEmail: 'a@fushan.com',
  });
  const r2 = callPost({
    action: 'createVersion',
    familyId: 'tpl_bbb',
    versionId: 'ver_222',
    name: 'DGF (Bản sao)',
    schema: {columns: []},
    createdBy: 'User B',
    createdByEmail: 'b@fushan.com',
  });
  assert.equal(r1.ok, true);
  assert.equal(r2.ok, true);
  assert.equal(r1.data.version.createdByEmail, 'a@fushan.com');
  assert.equal(r2.data.version.createdByEmail, 'b@fushan.com');

  // If client sends an already-taken versionId, server auto-regenerates a new UUID
  const r3 = callPost({
    action: 'createVersion',
    familyId: 'tpl_aaa',
    versionId: 'ver_111', // collision!
    name: 'DGF (Bản sao)',
    schema: {columns: []},
    createdBy: 'User C',
  });
  assert.equal(r3.ok, true);
  assert.notEqual(r3.data.version.versionId, 'ver_111');
  assert.match(r3.data.version.versionId, /^ver_/);

  const all = callGet({action: 'listAll'});
  assert.equal(all.data.families.length, 2);
  assert.equal(all.data.versions.length, 3);
});

/* ============================================================================
 * 3. FRONTEND WIRING: DUPLICATE AUTO-SYNC, ADMIN-ONLY TAB, UUID & AUTHOR
 * ========================================================================== */

test('useTemplateManager, TemplateModal & App.jsx wire UUID IDs, duplicate auto-sync, Admin-only tab & email display', () => {
  const mgrSrc = readText('src/hooks/useTemplateManager.js');
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const appSrc = readText('src/App.jsx');

  // UUID generation used instead of collision-prone slugs
  assert.match(mgrSrc, /generateTemplateFamilyId\(\)/);
  assert.match(mgrSrc, /generateTemplateVersionId\(\)/);

  // duplicateFamily immediately syncs to Google Sheets when webAppUrl is set
  const dupSection = mgrSrc.slice(
    mgrSrc.indexOf('const duplicateFamily'),
    mgrSrc.indexOf('const removeFamily'),
  );
  assert.match(dupSection, /templateSync\.createVersion\(/);
  assert.match(dupSection, /syncStatus:\s*'synced'/);
  assert.match(dupSection, /Đã nhân bản & đồng bộ/);

  // Duplicate Sync & Backup tab consolidated into /settings; TemplateModal shows Super Admin shortcut only
  assert.match(modalSrc, /isSuperAdmin = false/);
  assert.doesNotMatch(modalSrc, /id="tmWebAppUrl"/);
  assert.doesNotMatch(modalSrc, /id="tmApiKey"/);
  assert.match(modalSrc, /\{isSuperAdmin && onOpenSettings && \([\s\S]*?onOpenSettings/);

  // Author defaults from logged-in user (no hardcoded Lê Quang Thái) & email shown in history
  assert.doesNotMatch(modalSrc, /syncConfig\.defaultAuthor \|\| 'Lê Quang Thái'/);
  assert.match(modalSrc, /ver\.createdByEmail/);

  // App.jsx wires auth into useTemplateManager and TemplateModal
  assert.match(appSrc, /useTemplateManager\(notification\.showToast, auth\)/);
  assert.match(appSrc, /isAdmin=\{Boolean\(auth\.isAdmin\)\}/);
  assert.match(appSrc, /isSuperAdmin=\{Boolean\(auth\.isSuperAdmin\)\}/);
  assert.match(appSrc, /currentUser=\{auth\.user\}/);
});
