import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {
  DEFAULT_LEGACY_MODEL,
  buildModelKey,
  extractSpreadsheetId,
  formatModelBadgeLabel,
  groupModelsByProject,
  validateModelForm,
} from '../src/utils/modelRegistryHelpers.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const gsSrc = fs.readFileSync(
  path.join(rootDir, 'apps-script/OrderPacking.gs'),
  'utf8',
);
const syncSrc = fs.readFileSync(
  path.join(rootDir, 'src/services/orderPackingSync.js'),
  'utf8',
);
const storeSrc = fs.readFileSync(
  path.join(rootDir, 'src/hooks/useOrderPackingStore.js'),
  'utf8',
);
const pageSrc = fs.readFileSync(
  path.join(rootDir, 'src/pages/OrderPackingPage.jsx'),
  'utf8',
);

function createMockSpreadsheet(id, name, initialSheetNames = ['A1', 'Plan ship', 'Check sheet PK']) {
  const sheets = new Map();
  const makeSheet = (sheetName) => {
    const data = [];
    return {
      name: sheetName,
      data,
      getName: () => sheetName,
      getLastRow: () => data.length,
      setFrozenRows: () => {},
      getRange: (startRow, startCol, numRows = 1, numCols = 1) => ({
        getValue: () => data[startRow - 1]?.[startCol - 1] ?? '',
        getValues: () =>
          Array.from({ length: numRows }, (_, r) =>
            Array.from(
              { length: numCols },
              (__, c) => data[startRow - 1 + r]?.[startCol - 1 + c] ?? '',
            ),
          ),
        setValue: (v) => {
          while (data.length < startRow) data.push([]);
          data[startRow - 1][startCol - 1] = v;
        },
        setValues: (vals) => {
          for (let r = 0; r < vals.length; r++) {
            while (data.length < startRow + r) data.push([]);
            for (let c = 0; c < vals[r].length; c++) {
              data[startRow - 1 + r][startCol - 1 + c] = vals[r][c];
            }
          }
        },
        setFontWeight: () => {},
      }),
    };
  };
  for (const s of initialSheetNames) sheets.set(s, makeSheet(s));
  return {
    getId: () => id,
    getName: () => name,
    getSheetByName: (n) => sheets.get(n) || null,
    getSheets: () => [...sheets.values()],
    insertSheet: (n) => {
      const sh = makeSheet(n);
      sheets.set(n, sh);
      return sh;
    },
  };
}

function loadGsWithSpreadsheets(byId, registryId) {
  const sandbox = {
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    Date,
    RegExp,
    Math,
    Error,
    isFinite,
    isNaN,
    parseInt,
    parseFloat,
    SpreadsheetApp: {
      openById: (id) => {
        if (!byId.has(id)) throw new Error('Permission denied');
        return byId.get(id);
      },
      getActiveSpreadsheet: () => byId.get(registryId),
      flush: () => {},
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (k === 'SPREADSHEET_ID' ? registryId : ''),
      }),
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (t) => ({ setMimeType: () => JSON.parse(t) }),
    },
    LockService: {
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      computeHmacSha256Signature: () => [],
      base64EncodeWebSafe: () => '',
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(gsSrc, sandbox);
  return sandbox;
}

test('extractSpreadsheetId parses full Google Sheets URLs, raw IDs, and rejects invalid inputs', () => {
  const id = '1XsxoCnKBgrqE3dqpQc2jBmamT9_8XMnkUbUyaF3LLGw';
  assert.equal(
    extractSpreadsheetId(`  https://docs.google.com/spreadsheets/d/${id}/edit?gid=108#gid=108  `),
    id,
  );
  assert.equal(
    extractSpreadsheetId(`https://docs.google.com/spreadsheets/d/${id}/view`),
    id,
  );
  assert.equal(extractSpreadsheetId(id), id);
  assert.equal(extractSpreadsheetId('https://example.com/not-a-sheet'), '');
  assert.equal(extractSpreadsheetId('short'), '');
  assert.equal(extractSpreadsheetId('=HYPERLINK("bad")'), '');
  assert.equal(extractSpreadsheetId(''), '');
});

test('buildModelKey & formatModelBadgeLabel normalize projects and model names', () => {
  assert.equal(buildModelKey('p26', '4CS4'), 'P26_4CS4');
  assert.equal(buildModelKey('  P27  ', 'PKK4 Pro'), 'P27_PKK4_PRO');
  assert.equal(formatModelBadgeLabel({ project: 'p26', modelName: '4CS4' }), 'P26 · 4CS4');
  assert.equal(formatModelBadgeLabel(DEFAULT_LEGACY_MODEL), 'P26 · CGY4');
});

test('validateModelForm enforces required fields, valid link, uniqueness on create & edit', () => {
  const idA = '1AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA';
  const idB = '1BBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBB';
  const existing = [
    {
      modelKey: 'P26_CGY4',
      project: 'P26',
      modelName: 'CGY4',
      spreadsheetId: idA,
    },
  ];

  // Missing / invalid
  const bad = validateModelForm(
    { project: '', modelName: '', spreadsheetUrl: 'bad-url', a1SheetName: '=EVIL' },
    existing,
  );
  assert.equal(bad.ok, false);
  assert.ok(bad.errors.project);
  assert.ok(bad.errors.modelName);
  assert.ok(bad.errors.spreadsheetUrl);
  assert.ok(bad.errors.a1SheetName);

  // Duplicate modelKey
  const dupKey = validateModelForm(
    { project: 'P26', modelName: 'CGY4', spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${idB}/edit` },
    existing,
  );
  assert.equal(dupKey.ok, false);
  assert.ok(dupKey.errors.modelName);

  // Duplicate spreadsheetId
  const dupSheet = validateModelForm(
    { project: 'P26', modelName: '4CS4', spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${idA}/edit` },
    existing,
  );
  assert.equal(dupSheet.ok, false);
  assert.ok(dupSheet.errors.spreadsheetUrl);

  // Valid new model
  const okNew = validateModelForm(
    {
      project: 'p26',
      modelName: '4CS4',
      spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${idB}/edit?gid=0`,
    },
    existing,
  );
  assert.equal(okNew.ok, true);
  assert.equal(okNew.value.modelKey, 'P26_4CS4');
  assert.equal(okNew.value.spreadsheetId, idB);

  // Edit existing keeping own key & spreadsheetId -> OK
  const okEdit = validateModelForm(
    { project: 'P26', modelName: 'CGY4', spreadsheetUrl: idA },
    existing,
    { isEdit: true, originalKey: 'P26_CGY4' },
  );
  assert.equal(okEdit.ok, true);
});

test('groupModelsByProject groups P26/P27 cleanly and hides archived by default', () => {
  const list = [
    { modelKey: 'P26_CGY4', project: 'P26', modelName: 'CGY4', status: 'active' },
    { modelKey: 'P26_4CS4', project: 'P26', modelName: '4CS4', status: 'archived' },
    { modelKey: 'P27_PKK4', project: 'P27', modelName: 'PKK4', status: 'active' },
  ];
  const activeOnly = groupModelsByProject(list, { includeArchived: false });
  assert.deepEqual(activeOnly.projects, ['P26', 'P27']);
  assert.equal(activeOnly.byProject.P26.length, 1);
  assert.equal(activeOnly.byProject.P27.length, 1);

  const all = groupModelsByProject(list, { includeArchived: true });
  assert.equal(all.byProject.P26.length, 2);
});

test('OrderPacking.gs _Models registry auto-seeds CGY4, prevents duplicates, archives/restores, and inspects sheets', () => {
  const idLegacy = '1LEGACYCGY4SHEETID0000000000000000000000001';
  const id4cs4 = '1NEWSHEETID4CS40000000000000000000000000002';
  const ssLegacy = createMockSpreadsheet(idLegacy, 'P26 CGY4 Order Packing');
  const ss4cs4 = createMockSpreadsheet(id4cs4, 'P26 4CS4 Order Packing', [
    'Master A1',
    'Shipping Plan',
    'Check sheet PK',
  ]);
  const map = new Map([
    [idLegacy, ssLegacy],
    [id4cs4, ss4cs4],
  ]);
  const gs = loadGsWithSpreadsheets(map, idLegacy);

  // Backwards compatibility before _Models exists -> returns P26 · CGY4 default
  const initial = gs.readModelsFromRegistry(ssLegacy);
  assert.equal(initial.length, 1);
  assert.equal(initial[0].modelKey, 'P26_CGY4');
  assert.equal(initial[0].isLegacyDefault, true);

  // Add P26 · 4CS4 -> auto-creates _Models and auto-seeds P26 · CGY4 first!
  const addRes = gs.upsertModelInRegistry(ssLegacy, {
    mode: 'create',
    project: 'P26',
    modelName: '4CS4',
    spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${id4cs4}/edit`,
    a1SheetName: 'Master A1',
    planSheetName: 'Shipping Plan',
    pkSheetName: 'Check sheet PK',
    color: '#0ea5e9',
  });
  assert.equal(addRes.ok, true);
  assert.equal(addRes.models.length, 2);
  assert.equal(addRes.models[0].modelKey, 'P26_CGY4');
  assert.equal(addRes.models[1].modelKey, 'P26_4CS4');

  // Duplicate modelKey rejected
  const dup = gs.upsertModelInRegistry(ssLegacy, {
    mode: 'create',
    project: 'P26',
    modelName: '4CS4',
    spreadsheetId: '1ANOTHERVALIDSPREADSHEETID00000000000000003',
  });
  assert.equal(dup.ok, false);
  assert.match(dup.error, /MODEL_EXISTS/);

  // Duplicate spreadsheetId rejected
  const dupSheet = gs.upsertModelInRegistry(ssLegacy, {
    mode: 'create',
    project: 'P27',
    modelName: 'OTHER',
    spreadsheetId: id4cs4,
  });
  assert.equal(dupSheet.ok, false);
  assert.match(dupSheet.error, /MODEL_SHEET_DUPLICATE/);

  // Archive and restore
  const arch = gs.setModelStatusInRegistry(ssLegacy, 'P26_4CS4', 'archived');
  assert.equal(arch.ok, true);
  assert.equal(arch.models.find((m) => m.modelKey === 'P26_4CS4').status, 'archived');

  const rest = gs.setModelStatusInRegistry(ssLegacy, 'P26_4CS4', 'active');
  assert.equal(rest.ok, true);
  assert.equal(rest.models.find((m) => m.modelKey === 'P26_4CS4').status, 'active');

  // Inspect spreadsheet detects tabs and denies unshared sheet cleanly
  const insp = gs.inspectSpreadsheetById(`https://docs.google.com/spreadsheets/d/${id4cs4}/edit`);
  assert.equal(insp.ok, true);
  assert.equal(insp.data.spreadsheetName, 'P26 4CS4 Order Packing');
  assert.equal(insp.data.detected.planSheetName, 'Shipping Plan');

  const denied = gs.inspectSpreadsheetById('1UNSHAREDSHEETID000000000000000000000000009');
  assert.equal(denied.ok, false);
  assert.match(denied.error, /MODEL_SPREADSHEET_ACCESS_DENIED/);
});

test('OrderPacking.gs enforces verifyAdminJwt on upsertModel and setModelStatus while listModels stays public', () => {
  const listBlock = gsSrc.slice(
    gsSrc.indexOf("if (action === 'listModels')"),
    gsSrc.indexOf("if (action === 'inspectSpreadsheet')"),
  );
  assert.doesNotMatch(listBlock, /verifyAdminJwt/);

  const upsertBlock = gsSrc.slice(
    gsSrc.indexOf("if (action === 'upsertModel')"),
    gsSrc.indexOf("if (action === 'setModelStatus')"),
  );
  const statusBlock = gsSrc.slice(
    gsSrc.indexOf("if (action === 'setModelStatus')"),
    gsSrc.indexOf('const ss = openTargetSpreadsheet(body.spreadsheetId);'),
  );
  assert.match(upsertBlock, /verifyAdminJwt/);
  assert.match(statusBlock, /verifyAdminJwt/);
});

test('Frontend sync, store, and page wire spreadsheetId routing and clean state reset on model switch', () => {
  assert.match(syncSrc, /url\.searchParams\.set\('spreadsheetId',\s*spreadsheetId\)/);
  assert.match(syncSrc, /export function fetchOrderPackingModels/);
  assert.match(syncSrc, /export function inspectOrderPackingSpreadsheet/);
  assert.match(syncSrc, /export function upsertOrderPackingModel/);
  assert.match(syncSrc, /export function setOrderPackingModelStatus/);

  // Store uses effectiveSyncConfig on ALL writes and clears state on switchModel
  assert.match(storeSrc, /appendOrderPackingToSheet\(effectiveSyncConfig/);
  assert.match(storeSrc, /updateOrderPackingRowOnSheet\(effectiveSyncConfig/);
  assert.match(storeSrc, /upsertA1RowOnSheet\(effectiveSyncConfig/);
  assert.match(storeSrc, /deleteA1RowOnSheet\(effectiveSyncConfig/);
  assert.match(storeSrc, /setA1Rows\(\[\]\);[\s\S]*?planRows:\s*\[\],[\s\S]*?pkOverrides:\s*\{\}/);

  // Page mounts ModelManagerModal and resets filters/copy mode when switching models
  assert.match(pageSrc, /<ModelManagerModal/);
  assert.match(pageSrc, /aria(?:-label|Label)="Chọn dự án"/);
  assert.match(pageSrc, /aria(?:-label|Label)="Chọn Model"/);
  assert.match(pageSrc, /setPkCopyMode\(false\);/);
  assert.match(pageSrc, /setPkSelectedIds\(new Set\(\)\);/);
});
