import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {
  DEFAULT_COLUMN_MAPPING,
  normalizeColumnMapping,
  parseAliasList,
} from '../src/services/orderPacking.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const modalSrc = fs.readFileSync(
  path.join(rootDir, 'src/components/order-packing/DcShipmentImportModal.jsx'),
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
const gsSrc = fs.readFileSync(
  path.join(rootDir, 'apps-script/OrderPacking.gs'),
  'utf8',
);

function createMockSpreadsheet() {
  const sheets = new Map();

  function makeSheet(name) {
    const data = [];
    return {
      name,
      data,
      frozenRows: 0,
      colWidths: {},
      getLastRow: () => data.length,
      setFrozenRows: function (n) {
        this.frozenRows = n;
      },
      setColumnWidth: function (col, w) {
        this.colWidths[col] = w;
      },
      getRange: (startRow, startCol, numRows = 1, numCols = 1) => ({
        getValue: () => data[startRow - 1]?.[startCol - 1] ?? '',
        getValues: () =>
          Array.from({ length: numRows }, (_, r) =>
            Array.from(
              { length: numCols },
              (__, c) => data[startRow - 1 + r]?.[startCol - 1 + c] ?? '',
            ),
          ),
        setValue: (val) => {
          while (data.length < startRow) data.push([]);
          data[startRow - 1][startCol - 1] = val;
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
  }

  return {
    sheets,
    getName: () => 'ORDER PACKING TEST',
    getSheetByName: (name) => sheets.get(name) || null,
    insertSheet: (name) => {
      const s = makeSheet(name);
      sheets.set(name, s);
      return s;
    },
  };
}

function loadOrderPackingGsSandbox(mockSpreadsheet) {
  let lastJsonResponse = null;
  const props = new Map([['API_KEY', '']]);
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
      openById: () => mockSpreadsheet,
      getActiveSpreadsheet: () => mockSpreadsheet,
      flush: () => {},
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => props.get(k) || '',
      }),
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({
        setMimeType: () => {
          lastJsonResponse = JSON.parse(txt);
          return lastJsonResponse;
        },
      }),
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {},
      }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      computeHmacSha256Signature: () => [],
      base64EncodeWebSafe: () => '',
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(gsSrc, sandbox);
  return { sandbox, getLastResponse: () => lastJsonResponse };
}

test('DcShipmentImportModal allows ANY user (no Admin check) to open and edit column mapping', () => {
  assert.doesNotMatch(modalSrc, /\bcanEdit\b/);
  assert.match(modalSrc, /Tùy chỉnh cột/);
  assert.match(modalSrc, /\{mappingOpen && \(\s*<div className="op-dc-mapping-editor">/);
});

test('useOrderPackingStore saveColumnMapping does not enforce requireAdmin or throw FORBIDDEN_ADMIN_ONLY', () => {
  const fnStart = storeSrc.indexOf('const saveColumnMapping = useCallback(');
  assert.ok(fnStart !== -1, 'saveColumnMapping not found');
  const fnSlice = storeSrc.slice(fnStart, storeSrc.indexOf('const testSyncConnection', fnStart));
  assert.doesNotMatch(fnSlice, /requireAdmin/);
  assert.doesNotMatch(fnSlice, /FORBIDDEN_ADMIN_ONLY/);
  assert.match(fnSlice, /saveOrderPackingColumnMapping\(/);
});

test('OrderPackingPage removes "Chỉ xem & tạo từ file DC" readonly banner while keeping edit guards elsewhere', () => {
  assert.doesNotMatch(pageSrc, /Chỉ xem &amp; tạo từ file DC/);
  assert.doesNotMatch(pageSrc, /op-readonly-banner/);
  assert.doesNotMatch(pageSrc, /<DcShipmentImportModal[\s\S]*?canEdit=/);

  // Admin-only guards on Plan ship edit/add and Master A1 CRUD must remain intact
  assert.match(pageSrc, /const handleDeleteA1Row = async \(row\) => \{\s*if \(!canEdit/);
  assert.match(pageSrc, /\{canEdit && \(\s*<div className="op-toolbar-right">/);
});

test('OrderPacking.gs allows saveColumnMapping WITHOUT authToken and persists/updates _AppConfig tab', () => {
  const ss = createMockSpreadsheet();
  const { sandbox, getLastResponse } = loadOrderPackingGsSandbox(ss);

  // Guest / non-admin request (no authToken!) creates _AppConfig and saves mapping
  const payload1 = {
    action: 'saveColumnMapping',
    columnMapping: {
      dcSource: {
        shipDate: 'Shipping Date, Ship Date',
        sku: 'GPN, SKU',
        qty: 'SHIPPING QTY',
      },
      planDest: {
        shipDate: 'd',
        sku: 'H',
        qty: 'I',
      },
      pkDest: {
        dn: 'h',
        palletQty: 'o',
      },
    },
  };
  sandbox.doPost({ postData: { contents: JSON.stringify(payload1) } });
  const res1 = getLastResponse();
  assert.equal(res1.ok, true);
  assert.equal(res1.data.columnMappingMeta.sheetName, '_AppConfig');
  assert.equal(res1.data.columnMapping.planDest.shipDate, 'D');
  assert.equal(res1.data.columnMapping.pkDest.dn, 'H');
  assert.equal(res1.data.columnMapping.pkDest.palletQty, 'O');

  const cfgSheet = ss.getSheetByName('_AppConfig');
  assert.ok(cfgSheet, '_AppConfig sheet must be created');
  assert.equal(cfgSheet.data.length, 2); // header + 1 key row

  // Second update by another guest updates the SAME row in-place (no duplicate row)
  const payload2 = {
    action: 'saveColumnMapping',
    columnMapping: {
      dcSource: {
        qty: 'NEW QTY COL',
      },
      planDest: {
        qty: 'z',
      },
    },
  };
  sandbox.doPost({ postData: { contents: JSON.stringify(payload2) } });
  const res2 = getLastResponse();
  assert.equal(res2.ok, true);
  assert.equal(cfgSheet.data.length, 2);
  assert.equal(res2.data.columnMapping.planDest.qty, 'Z');
  assert.equal(res2.data.columnMapping.dcSource.qty, 'NEW QTY COL');
});

test('OrderPacking.gs STILL enforces verifyAdminJwt on manual append, updateOrderPackingRow, upsertA1Row, deleteA1Row', () => {
  const saveStart = gsSrc.indexOf("if (action === 'saveColumnMapping')");
  const appendStart = gsSrc.indexOf("if (action === 'appendOrderPacking')");
  const updateStart = gsSrc.indexOf("if (action === 'updateOrderPackingRow')");
  const upsertA1Start = gsSrc.indexOf("if (action === 'upsertA1Row')");
  const deleteA1Start = gsSrc.indexOf("if (action === 'deleteA1Row')");

  const saveBlock = gsSrc.slice(saveStart, appendStart);
  assert.doesNotMatch(saveBlock, /verifyAdminJwt/);

  const appendBlock = gsSrc.slice(appendStart, updateStart);
  const updateBlock = gsSrc.slice(updateStart, upsertA1Start);
  const upsertA1Block = gsSrc.slice(upsertA1Start, deleteA1Start);
  const deleteA1Block = gsSrc.slice(deleteA1Start, deleteA1Start + 400);

  assert.match(appendBlock, /verifyAdminJwt/);
  assert.match(updateBlock, /verifyAdminJwt/);
  assert.match(upsertA1Block, /verifyAdminJwt/);
  assert.match(deleteA1Block, /verifyAdminJwt/);
});

test('normalizeColumnMapping trims whitespace, uppercases letters, and falls back safely on invalid input', () => {
  const normalized = normalizeColumnMapping({
    dcSource: {
      shipDate: '  Ship Date ,  Ngày giao ,  ',
      sku: '',
    },
    planDest: {
      shipDate: '  e  ',
      sku: '123INVALID',
    },
    pkDest: {
      dn: ' g ',
      palletQty: '???',
    },
  });
  assert.deepEqual(parseAliasList(normalized.dcSource.shipDate), ['Ship Date', 'Ngày giao']);
  assert.equal(normalized.dcSource.shipDate, 'Ship Date ,  Ngày giao ,');
  assert.equal(normalized.planDest.shipDate, 'E');
  assert.equal(normalized.dcSource.sku, DEFAULT_COLUMN_MAPPING.dcSource.sku);
  assert.equal(normalized.planDest.sku, DEFAULT_COLUMN_MAPPING.planDest.sku);
  assert.equal(normalized.pkDest.dn, 'G');
  assert.equal(normalized.pkDest.palletQty, DEFAULT_COLUMN_MAPPING.pkDest.palletQty);
});
