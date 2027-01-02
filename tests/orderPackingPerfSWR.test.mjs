import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {createModelDataCache} from '../src/utils/modelDataCache.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

function createMockDrive() {
  let seq = 0;
  const foldersById = new Map();
  const makeIter = (items) => {
    let i = 0;
    return {hasNext: () => i < items.length, next: () => items[i++]};
  };
  const makeFile = (name, content = '') => {
    let data = String(content);
    let trashed = false;
    return {
      getName: () => name,
      getSize: () => Buffer.byteLength(data, 'utf8'),
      getBlob: () => ({getDataAsString: () => data}),
      setContent: (next) => {
        data = String(next);
      },
      setTrashed: (v) => {
        trashed = Boolean(v);
      },
      isTrashed: () => trashed,
      _read: () => data,
    };
  };
  const makeFolder = (name, id = null) => {
    const folderId = id || `fld_${++seq}`;
    const subfolders = [];
    const files = [];
    const folder = {
      getId: () => folderId,
      getName: () => name,
      _subfolders: subfolders,
      _files: files,
      getFoldersByName: (n) => makeIter(subfolders.filter((f) => f.getName() === n)),
      getFolders: () => makeIter(subfolders),
      createFolder: (n) => {
        const sub = makeFolder(n);
        subfolders.push(sub);
        return sub;
      },
      getFilesByName: (n) => makeIter(files.filter((f) => !f.isTrashed() && f.getName() === n)),
      getFiles: () => makeIter(files.filter((f) => !f.isTrashed())),
      createFile: (n, content = '') => {
        const file = makeFile(n, content);
        files.push(file);
        return file;
      },
    };
    foldersById.set(folderId, folder);
    return folder;
  };
  const root = makeFolder('ORDER PACKING', '16MPjw5LLU1gYIWtSkx2TrMmzG99bvyg7');
  return {
    DriveApp: {
      getFolderById: (id) => {
        const f = foldersById.get(id);
        if (!f) throw new Error(`Not found: ${id}`);
        return f;
      },
    },
    readEntries: () => {
      const entries = [];
      const walk = (fld) => {
        for (const f of fld._files) {
          if (!f.isTrashed()) {
            for (const line of f._read().trim().split('\n')) {
              if (line.trim()) entries.push(JSON.parse(line));
            }
          }
        }
        for (const sub of fld._subfolders) walk(sub);
      };
      walk(root);
      return entries;
    },
  };
}

function loadDriveLogger() {
  const drive = createMockDrive();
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
    DriveApp: drive.DriveApp,
    SpreadsheetApp: {getActiveSpreadsheet: () => null},
    PropertiesService: {
      getScriptProperties: () => ({getProperty: () => '', setProperty: () => {}}),
    },
    LockService: {
      getScriptLock: () => ({tryLock: () => true, releaseLock: () => {}}),
    },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      newBlob: (s) => ({getBytes: () => Buffer.from(String(s), 'utf8')}),
      base64Decode: (s) => Array.from(Buffer.from(String(s), 'base64')),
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
  vm.runInContext(readText('apps-script/DriveLogger.gs'), sandbox, {
    filename: 'DriveLogger.gs',
  });
  return {sandbox, drive};
}

function loadOrderPackingPerfEnv({registryId = '', cacheStore = new Map()} = {}) {
  const openByIdCalls = [];
  const requestedRanges = [];

  const makeSheet = (name, rows, forcedLastCol) => ({
    getName: () => name,
    getLastRow: () => rows.length,
    getLastColumn: () => forcedLastCol,
    getRange: (r, c, nr, nc) => {
      requestedRanges.push({sheet: name, r, c, nr, nc});
      return {
        getValues: () =>
          Array.from({length: nr}, (_, i) =>
            Array.from({length: nc}, (__, j) => rows[r - 1 + i]?.[c - 1 + j] ?? ''),
          ),
      };
    },
  });

  const regSheetCfg = makeSheet(
    '_AppConfig',
    [
      ['key', 'value', 'updatedAt'],
      [
        'orderPackingColumnMapping:default',
        JSON.stringify({planDest: {shipDate: 'D', sku: 'H', qty: 'I', dn: 'J'}}),
        '2027-01-01T00:00:00Z',
      ],
    ],
    3,
  );
  const regSs = {
    getId: () => registryId,
    getName: () => 'CENTRAL_DB',
    getSheetByName: (n) => (n === '_AppConfig' ? regSheetCfg : null),
  };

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
    parseInt,
    parseFloat,
    isNaN,
    Logger: {log: () => {}},
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (k === 'REGISTRY_SPREADSHEET_ID' ? registryId : ''),
      }),
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => (cacheStore.has(k) ? cacheStore.get(k) : null),
        put: (k, v) => cacheStore.set(k, String(v)),
        remove: (k) => cacheStore.delete(k),
      }),
    },
    SpreadsheetApp: {
      openById: (id) => {
        openByIdCalls.push(id);
        if (id === registryId) return regSs;
        throw new Error(`Unknown ss: ${id}`);
      },
      getActiveSpreadsheet: () => null,
    },
    Utilities: {
      formatDate: () => '2027-01-02',
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(readText('apps-script/OrderPacking.gs'), sandbox, {
    filename: 'OrderPacking.gs',
  });
  return {sandbox, openByIdCalls, requestedRanges, cacheStore, makeSheet};
}

// ==================== 1. RAM SWR Model Data Cache Tests ====================

test('modelDataCache stores, retrieves case-insensitively, and copies arrays defensively', () => {
  let now = 1000;
  const cache = createModelDataCache({maxEntries: 3, ttlMs: 5000, nowFn: () => now});

  const a1 = [{sku: 'SKU-1'}];
  const plan = [{dn: '86801', qty: 100}];
  assert.equal(cache.set('  p26_4cs4 ', {a1Rows: a1, planRows: plan, spreadsheetName: 'P26 4CS4', syncedAt: 't1'}), true);
  assert.equal(cache.size(), 1);
  assert.equal(cache.has('P26_4CS4'), true);

  // External mutation must not corrupt cached snapshot
  a1.push({sku: 'MUTATED'});
  const hit = cache.get('P26_4CS4');
  assert.equal(hit.a1Rows.length, 1);
  assert.equal(hit.planRows.length, 1);
  assert.equal(hit.spreadsheetName, 'P26 4CS4');

  // Mutating returned array must not corrupt cache
  hit.planRows.push({dn: 'EVIL'});
  assert.equal(cache.get('p26_4cs4').planRows.length, 1);
});

test('modelDataCache enforces LRU eviction and TTL expiration cleanly', () => {
  let now = 0;
  const cache = createModelDataCache({maxEntries: 2, ttlMs: 1000, nowFn: () => now});

  cache.set('M1', {a1Rows: [{sku: '1'}], planRows: []});
  now = 100;
  cache.set('M2', {a1Rows: [{sku: '2'}], planRows: []});
  // Touch M1 so M2 becomes least-recently-used
  now = 200;
  assert.ok(cache.get('M1'));
  now = 300;
  cache.set('M3', {a1Rows: [{sku: '3'}], planRows: []});

  assert.equal(cache.has('M1'), true);
  assert.equal(cache.has('M2'), false);
  assert.equal(cache.has('M3'), true);

  // Advance past TTL -> expired entries return null and are purged
  now = 1500;
  assert.equal(cache.get('M1'), null);
  assert.equal(cache.get('M3'), null);
  assert.equal(cache.size(), 0);
});

test('modelDataCache supports partial patch, invalidate, clear & invalid inputs', () => {
  let now = 1000;
  const cache = createModelDataCache({maxEntries: 4, ttlMs: 5000, nowFn: () => now});

  assert.equal(cache.set('', {a1Rows: []}), false);
  assert.equal(cache.set('X', null), false);
  assert.equal(cache.patch('MISSING', {a1Rows: []}), false);
  assert.equal(cache.invalidate(''), false);

  cache.set('P26_CGY4', {
    a1Rows: [{sku: 'OLD_A1'}],
    planRows: [{dn: 'OLD_DN'}],
    spreadsheetName: 'CGY4',
    syncedAt: 't1',
  });
  now = 2000;
  assert.equal(cache.patch('P26_CGY4', {planRows: [{dn: 'NEW_DN'}], syncedAt: 't2'}), true);
  const patched = cache.get('P26_CGY4');
  assert.equal(patched.a1Rows[0].sku, 'OLD_A1');
  assert.equal(patched.planRows[0].dn, 'NEW_DN');
  assert.equal(patched.syncedAt, 't2');

  assert.equal(cache.invalidate('p26_cgy4'), true);
  assert.equal(cache.get('P26_CGY4'), null);

  cache.set('A', {a1Rows: [], planRows: []});
  cache.set('B', {a1Rows: [], planRows: []});
  cache.clear();
  assert.equal(cache.size(), 0);
});

// ==================== 2. DriveLogger Read-Skip Optimization ====================

test('DriveLogger skips Drive writes for successful read-only GET actions but STILL logs failures & exceptions', () => {
  const {sandbox, drive} = loadDriveLogger();
  const okJson = () =>
    sandbox.ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType('application/json');
  const errJson = (code) =>
    sandbox.ContentService.createTextOutput(JSON.stringify({ok: false, error: code})).setMimeType('application/json');

  // Healthy read actions -> 0 Drive writes!
  for (const action of ['ping', 'listModels', 'load', 'getColumnMapping', 'getAppConfig', 'inspectSpreadsheet']) {
    sandbox.withAuditLogMiddleware('OrderPacking.gs', 'GET', {parameter: {action}}, okJson);
  }
  assert.equal(drive.readEntries().length, 0, 'Successful read actions must skip Drive writes');

  // Rejected read action (load) -> MUST be logged as WARN!
  sandbox.withAuditLogMiddleware(
    'OrderPacking.gs',
    'GET',
    {parameter: {action: 'load', modelKey: 'P26_4CS4'}},
    () => errJson('MODEL_SPREADSHEET_ACCESS_DENIED'),
  );

  // Exception in read action -> MUST be logged as ERROR and rethrown!
  assert.throws(() => {
    sandbox.withAuditLogMiddleware(
      'OrderPacking.gs',
      'GET',
      {parameter: {action: 'listModels'}},
      () => {
        throw new Error('Sheet crashed');
      },
    );
  }, /Sheet crashed/);

  // appendClientLogs must ALWAYS be skipped (prevent recursive logging)
  sandbox.withAuditLogMiddleware(
    'Code.gs',
    'POST',
    {postData: {contents: JSON.stringify({action: 'appendClientLogs'})}},
    () => errJson('LOCK_BUSY'),
  );

  // Write action (POST) -> ALWAYS logged as INFO on success!
  sandbox.withAuditLogMiddleware(
    'OrderPacking.gs',
    'POST',
    {postData: {contents: JSON.stringify({action: 'updateOrderPackingRow'})}},
    okJson,
  );

  const entries = drive.readEntries();
  assert.equal(entries.length, 3);
  assert.equal(entries[0].action, 'GET:load');
  assert.equal(entries[0].level, 'WARN');
  assert.equal(entries[0].error, 'MODEL_SPREADSHEET_ACCESS_DENIED');
  assert.equal(entries[1].action, 'GET:listModels');
  assert.equal(entries[1].level, 'ERROR');
  assert.equal(entries[2].action, 'POST:updateOrderPackingRow');
  assert.equal(entries[2].level, 'INFO');
});

// ==================== 3. OrderPacking.gs Cache-First Registry & Tight Bounds ====================

test('OrderPacking.gs readColumnMappingFast avoids openById(registryId) when CacheService is warm', () => {
  const regId = 'REG_FAST_ID_1234567890';
  const cacheStore = new Map();
  const targetSs = {
    getId: () => 'TARGET_SS_ID_12345',
    getSheetByName: () => null,
  };

  // Cold miss -> opens registry spreadsheet ONCE and populates cache
  const envCold = loadOrderPackingPerfEnv({registryId: regId, cacheStore});
  const m1 = JSON.parse(JSON.stringify(envCold.sandbox.readColumnMappingFast(targetSs, 'P26_4CS4')));
  assert.equal(m1.mapping.planDest.shipDate, 'D');
  assert.equal(envCold.openByIdCalls.length, 1);

  // Warm hit (fresh execution sandbox sharing CacheService!) -> 0 openById calls!
  const envWarm = loadOrderPackingPerfEnv({registryId: regId, cacheStore});
  const m2 = JSON.parse(JSON.stringify(envWarm.sandbox.readColumnMappingFast(targetSs, 'P26_4CS4')));
  assert.equal(m2.mapping.planDest.shipDate, 'D');
  assert.equal(envWarm.openByIdCalls.length, 0, 'Warm CacheService must skip SpreadsheetApp.openById(registryId)');
});

test('OrderPacking.gs readA1Sheet and readPlanShipSheet cap trailing blank columns while honoring custom mappings', () => {
  const env = loadOrderPackingPerfEnv();
  const a1Sheet = env.makeSheet(
    'A1',
    [
      ['TT', 'Model', 'SKU', 'CT', 'Box/layer', 'Layer/pallet'],
      [1, '4CS4', 'SKU-1', 10, 30, 4],
    ],
    55, // Bloated sheet with trailing blank formatted cols
  );
  env.sandbox.readA1Sheet(a1Sheet);
  assert.equal(env.requestedRanges[0].nc, 24, 'readA1Sheet must cap columns at 24 instead of 40');

  env.requestedRanges.length = 0;
  const planSheet = env.makeSheet(
    'Plan ship',
    [
      ['', '', '', 'Ship Date', '', '', '', 'SKU', 'QTY', 'DN'],
      ['', '', '', '2027-01-05', '', '', '', 'SKU-1', 100, '86801'],
    ],
    70, // Bloated sheet with trailing blank cols
  );
  env.sandbox.readPlanShipSheet(planSheet, 'Asia/Ho_Chi_Minh', {
    planDest: {minDataRow: 2, shipDate: 'D', sku: 'H', qty: 'I', dn: 'J', ncuCu: 'V'},
  });
  assert.equal(env.requestedRanges[0].nc, 30, 'readPlanShipSheet must cap default columns at 30 instead of 60');

  // When a model maps a column beyond 30 (e.g. AH = 34), bound auto-grows to include it safely!
  env.requestedRanges.length = 0;
  env.sandbox.readPlanShipSheet(planSheet, 'Asia/Ho_Chi_Minh', {
    planDest: {minDataRow: 2, shipDate: 'D', sku: 'H', qty: 'I', dn: 'J', ncuCu: 'AH'},
  });
  assert.equal(env.requestedRanges[0].nc, 38, 'readPlanShipSheet must auto-grow to maxConfiguredCol + 4');
});

// ==================== 4. Store Wiring Checks ====================

test('useOrderPackingStore wires RAM SWR cache, parallel F5 load, dedup guard & mutation invalidation', () => {
  const storeSrc = readText('src/hooks/useOrderPackingStore.js');

  assert.match(storeSrc, /createModelDataCache\(/);
  assert.match(storeSrc, /modelDataCacheRef\.current\.get\(target\.modelKey\)/);
  assert.match(storeSrc, /modelDataCacheRef\.current\.set\(token\.modelKey/);
  assert.match(storeSrc, /modelDataCacheRef\.current\.patch\(token\.modelKey/);
  assert.match(storeSrc, /modelDataCacheRef\.current\.clear\(\)/);
  assert.ok(
    (storeSrc.match(/modelDataCacheRef\.current\.invalidate\(activeModel\?\.modelKey\)/g) || []).length >= 4,
    'All 4 Live DB mutations must invalidate RAM cache',
  );
  assert.match(storeSrc, /const hasCachedActiveModel = Boolean\(isLiveDb && activeModel\?\.spreadsheetId\);/);
  assert.match(storeSrc, /lastAutoSyncTargetRef\.current === targetKey/);
});
