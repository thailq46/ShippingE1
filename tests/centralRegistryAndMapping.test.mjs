import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';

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
      setColumnWidth: () => {},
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
    getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh',
    getSheetByName: (n) => sheets.get(n) || null,
    getSheets: () => [...sheets.values()],
    insertSheet: (n) => {
      const sh = makeSheet(n);
      sheets.set(n, sh);
      return sh;
    },
  };
}

function loadCentralGs(byId, { legacyId = '', registryId = '', apiKey = '' } = {}) {
  const logs = [];
  const props = new Map([
    ['SPREADSHEET_ID', legacyId],
    ['REGISTRY_SPREADSHEET_ID', registryId],
    ['API_KEY', apiKey],
  ]);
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
    Logger: { log: (msg) => logs.push(String(msg)) },
    SpreadsheetApp: {
      openById: (id) => {
        if (!byId.has(id)) throw new Error('Permission denied: ' + id);
        return byId.get(id);
      },
      getActiveSpreadsheet: () => byId.get(legacyId) || null,
      flush: () => {},
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => props.get(k) || '',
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
  return { gs: sandbox, logs };
}

const ID_CENTRAL = '1CENTRALDBCODEGS000000000000000000000000001';
const ID_CGY4 = '1P26CGY4SPREADSHEET000000000000000000000002';
const ID_4CS4 = '1P264CS4SPREADSHEET000000000000000000000003';
const ID_PKK4 = '1P26PKK4SPREADSHEET000000000000000000000004';

function buildFixture() {
  const centralSs = createMockSpreadsheet(ID_CENTRAL, 'DeliveryV2 Central DB', ['Users', 'Template_Families']);
  const cgy4Ss = createMockSpreadsheet(ID_CGY4, 'P26 CGY4 Order Packing');
  const cs4Ss = createMockSpreadsheet(ID_4CS4, 'P26 4CS4 Order Packing');
  const pkk4Ss = createMockSpreadsheet(ID_PKK4, 'P26 PKK4 Order Packing');
  const byId = new Map([
    [ID_CENTRAL, centralSs],
    [ID_CGY4, cgy4Ss],
    [ID_4CS4, cs4Ss],
    [ID_PKK4, pkk4Ss],
  ]);
  return { centralSs, cgy4Ss, cs4Ss, pkk4Ss, byId };
}

test('REGISTRY_SPREADSHEET_ID routes _Models to Central DB (Code.gs); falls back safely when unset', () => {
  const { centralSs, cgy4Ss, byId } = buildFixture();

  // With REGISTRY_SPREADSHEET_ID set -> opens Central DB
  const { gs: gsCentral } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: ID_CENTRAL });
  assert.equal(gsCentral.openRegistrySpreadsheet().getId(), ID_CENTRAL);

  // Without REGISTRY_SPREADSHEET_ID -> backwards-compatible fallback to SPREADSHEET_ID (CGY4)
  const { gs: gsFallback } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: '' });
  assert.equal(gsFallback.openRegistrySpreadsheet().getId(), ID_CGY4);

  // Adding a model writes _Models to Central DB, NOT inside CGY4!
  const res = gsCentral.upsertModelInRegistry(gsCentral.openRegistrySpreadsheet(), {
    mode: 'create',
    project: 'P26',
    modelName: '4CS4',
    spreadsheetId: ID_4CS4,
  });
  assert.equal(res.ok, true);
  assert.ok(centralSs.getSheetByName('_Models'), '_Models must be created in Central DB');
  assert.equal(cgy4Ss.getSheetByName('_Models'), null, '_Models must NOT be created in CGY4');
});

test('4-tier _AppConfig mapping inheritance: default -> legacy -> central default -> per-model override', () => {
  const { centralSs, cgy4Ss, cs4Ss, pkk4Ss, byId } = buildFixture();
  const { gs } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: ID_CENTRAL });

  // TIER 4: Fresh Central DB & fresh model -> hardcoded DEFAULT_COLUMN_MAPPING
  const tier4 = gs.readColumnMappingFromSheet(cs4Ss, 'P26_4CS4', centralSs);
  assert.equal(tier4.source, 'default');
  assert.equal(tier4.scope, 'code');
  assert.equal(tier4.mapping.planDest.qty, 'I');

  // TIER 3: Legacy _AppConfig inside CGY4 file -> picked up cleanly when Central DB is empty
  gs.saveColumnMappingToSheet(cgy4Ss, {
    dcSource: { qty: 'LEGACY_QTY' },
    planDest: { qty: 'M' },
  });
  const tier3 = gs.readColumnMappingFromSheet(cgy4Ss, 'P26_CGY4', centralSs);
  assert.equal(tier3.source, 'legacy_model_sheet');
  assert.equal(tier3.mapping.dcSource.qty, 'LEGACY_QTY');
  assert.equal(tier3.mapping.planDest.qty, 'M');

  // TIER 2: Shared default in Central DB -> CGY4, 4CS4, AND PKK4 ALL inherit it!
  gs.saveColumnMappingToSheet(
    centralSs,
    {
      dcSource: { qty: 'SHARED_SHIP_QTY' },
      planDest: { qty: 'K' },
    },
    '',
    centralSs,
  );
  for (const [ssObj, mk] of [
    [cgy4Ss, 'P26_CGY4'],
    [cs4Ss, 'P26_4CS4'],
    [pkk4Ss, 'P26_PKK4'],
  ]) {
    const inherited = gs.readColumnMappingFromSheet(ssObj, mk, centralSs);
    assert.equal(inherited.source, 'sheet');
    assert.equal(inherited.scope, 'default');
    assert.equal(inherited.configKey, 'orderPackingColumnMapping:default');
    assert.equal(inherited.mapping.dcSource.qty, 'SHARED_SHIP_QTY');
    assert.equal(inherited.mapping.planDest.qty, 'K');
  }

  // TIER 1: Per-model override for P26_4CS4 -> ONLY 4CS4 changes, CGY4 & PKK4 stay on default!
  const saved4cs4 = gs.saveColumnMappingToSheet(
    cs4Ss,
    {
      dcSource: { qty: '4CS4_CUSTOM_QTY' },
      planDest: { qty: 'z' },
    },
    '  p26_4cs4\u00A0 ',
    centralSs,
  );
  assert.equal(saved4cs4.configKey, 'orderPackingColumnMapping:P26_4CS4');
  assert.equal(saved4cs4.scope, 'model');
  // Zero tab pollution inside 4CS4 spreadsheet!
  assert.equal(cs4Ss.getSheetByName('_AppConfig'), null);

  const read4cs4 = gs.readColumnMappingFromSheet(cs4Ss, 'P26_4CS4', centralSs);
  assert.equal(read4cs4.scope, 'model');
  assert.equal(read4cs4.mapping.dcSource.qty, '4CS4_CUSTOM_QTY');
  assert.equal(read4cs4.mapping.planDest.qty, 'Z');

  const readPkk4 = gs.readColumnMappingFromSheet(pkk4Ss, 'P26_PKK4', centralSs);
  assert.equal(readPkk4.scope, 'default');
  assert.equal(readPkk4.mapping.dcSource.qty, 'SHARED_SHIP_QTY');

  const readCgy4 = gs.readColumnMappingFromSheet(cgy4Ss, 'P26_CGY4', centralSs);
  assert.equal(readCgy4.scope, 'default');
  assert.equal(readCgy4.mapping.dcSource.qty, 'SHARED_SHIP_QTY');

  // Repeated save for P26_4CS4 updates IN-PLACE (no duplicate key row in Central DB _AppConfig)
  const cfgSheet = centralSs.getSheetByName('_AppConfig');
  const rowCountBefore = cfgSheet.data.length;
  gs.saveColumnMappingToSheet(
    cs4Ss,
    { dcSource: { qty: '4CS4_UPDATED_QTY' }, planDest: { qty: 'AA' } },
    'P26_4CS4',
    centralSs,
  );
  assert.equal(cfgSheet.data.length, rowCountBefore);
  assert.equal(
    gs.readColumnMappingFromSheet(cs4Ss, 'P26_4CS4', centralSs).mapping.planDest.qty,
    'AA',
  );
});

test('Corrupt JSON in Central DB _AppConfig falls back gracefully without crashing', () => {
  const { centralSs, pkk4Ss, byId } = buildFixture();
  const { gs, logs } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: ID_CENTRAL });

  const cfg = centralSs.insertSheet('_AppConfig');
  cfg.getRange(1, 1, 1, 4).setValues([['key', 'value', 'updatedAt', 'note']]);
  cfg.getRange(2, 1, 1, 4).setValues([['orderPackingColumnMapping:P26_PKK4', '{BAD_JSON', '', '']]);
  cfg.getRange(3, 1, 1, 4).setValues([
    ['orderPackingColumnMapping:default', JSON.stringify({ planDest: { qty: 'Q' } }), '', ''],
  ]);

  const res = gs.readColumnMappingFromSheet(pkk4Ss, 'P26_PKK4', centralSs);
  assert.equal(res.scope, 'default');
  assert.equal(res.mapping.planDest.qty, 'Q');
  assert.ok(logs.some((l) => l.includes('Invalid column mapping JSON')));
});

test('migrateLegacyRegistryToCentralDb copies CGY4/4CS4/PKK4 + legacy _AppConfig idempotently', () => {
  const { centralSs, cgy4Ss, byId } = buildFixture();
  const { gs } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: ID_CENTRAL });

  // Seed legacy _Models & _AppConfig inside P26 CGY4 (matching user's real screenshot!)
  gs.upsertModelInRegistry(cgy4Ss, {
    mode: 'create',
    project: 'P26',
    modelName: '4CS4',
    spreadsheetId: ID_4CS4,
    color: '#0ea5e9',
  });
  gs.upsertModelInRegistry(cgy4Ss, {
    mode: 'create',
    project: 'P26',
    modelName: 'PKK4',
    spreadsheetId: ID_PKK4,
    color: '#10b981',
  });
  gs.saveColumnMappingToSheet(cgy4Ss, {
    dcSource: { sku: 'GPN_MIGRATED' },
    planDest: { sku: 'H' },
  });

  // 1st migration
  const m1 = gs.migrateLegacyRegistryToCentralDb();
  assert.equal(m1.ok, true);
  assert.equal(m1.migratedMapping, true);
  assert.ok(centralSs.getSheetByName('_Models'));
  assert.equal(gs.readModelsFromRegistry(centralSs).length, 3);
  assert.deepEqual(
    JSON.parse(JSON.stringify(gs.readModelsFromRegistry(centralSs).map((m) => m.modelKey))),
    ['P26_CGY4', 'P26_4CS4', 'P26_PKK4'],
  );
  assert.equal(
    gs.readColumnMappingFromSheet(cgy4Ss, 'P26_CGY4', centralSs).mapping.dcSource.sku,
    'GPN_MIGRATED',
  );

  // 2nd migration is IDEMPOTENT (0 duplicates created!)
  const m2 = gs.migrateLegacyRegistryToCentralDb();
  assert.equal(m2.migratedModels, 0);
  assert.equal(gs.readModelsFromRegistry(centralSs).length, 3);
});

test('migrateLegacyRegistryToCentralDb throws helpful error when REGISTRY_SPREADSHEET_ID is missing', () => {
  const { byId } = buildFixture();
  const { gs } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: '' });
  assert.throws(
    () => gs.migrateLegacyRegistryToCentralDb(),
    /REGISTRY_SPREADSHEET_ID/,
  );
});

test('doGet listModels/getColumnMapping and doPost saveColumnMapping work end-to-end with Central DB', () => {
  const { centralSs, cs4Ss, byId } = buildFixture();
  const { gs } = loadCentralGs(byId, { legacyId: ID_CGY4, registryId: ID_CENTRAL });

  // Non-admin saves custom column mapping for P26_4CS4 via doPost -> goes to Central DB!
  const saveRes = gs.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'saveColumnMapping',
        spreadsheetId: ID_4CS4,
        modelKey: 'P26_4CS4',
        columnMapping: {
          dcSource: { qty: 'SHIP_4CS4' },
          planDest: { qty: 'R' },
        },
      }),
    },
  });
  assert.equal(saveRes.ok, true);
  assert.equal(saveRes.data.columnMappingMeta.configKey, 'orderPackingColumnMapping:P26_4CS4');
  assert.equal(cs4Ss.getSheetByName('_AppConfig'), null);
  assert.ok(centralSs.getSheetByName('_AppConfig'));

  // doGet getColumnMapping for 4CS4 returns custom R; for PKK4 returns default I
  const get4cs4 = gs.doGet({
    parameter: { action: 'getColumnMapping', spreadsheetId: ID_4CS4, modelKey: 'P26_4CS4' },
  });
  assert.equal(get4cs4.data.columnMapping.planDest.qty, 'R');

  const getPkk4 = gs.doGet({
    parameter: { action: 'getColumnMapping', spreadsheetId: ID_PKK4, modelKey: 'P26_PKK4' },
  });
  assert.equal(getPkk4.data.columnMapping.planDest.qty, 'I');
});

test('Frontend sync and store forward modelKey on data/mapping calls and strip it on registry calls', () => {
  assert.match(syncSrc, /url\.searchParams\.set\('modelKey',\s*modelKey\)/);
  assert.match(syncSrc, /modelKey && !payload\.modelKey/);
  assert.match(syncSrc, /spreadsheetId:\s*'',\s*modelKey:\s*''/);
  assert.match(storeSrc, /modelKey:\s*activeModel\?\.modelKey \|\| ''/);
  assert.match(storeSrc, /modelKey:\s*target\.modelKey/);
});
