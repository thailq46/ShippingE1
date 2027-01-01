import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import * as XLSX from 'xlsx';
import { parseDcShipmentFile } from '../src/services/orderPacking.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const workerSrc = fs.readFileSync(
  path.join(rootDir, 'src/workers/dcShipmentParser.worker.js'),
  'utf8',
);
const modalSrc = fs.readFileSync(
  path.join(rootDir, 'src/components/order-packing/DcShipmentImportModal.jsx'),
  'utf8',
);
const orderPackingSrc = fs.readFileSync(
  path.join(rootDir, 'src/services/orderPacking.js'),
  'utf8',
);
const cssSrc = fs.readFileSync(
  path.join(rootDir, 'src/styles/order-packing.css'),
  'utf8',
);

test('parseDcShipmentFile uses lightweight SheetJS options (skips formulas, styles, HTML, VBA)', () => {
  const fnStart = orderPackingSrc.indexOf('export function parseDcShipmentFile');
  assert.ok(fnStart !== -1);
  const fnSlice = orderPackingSrc.slice(fnStart, fnStart + 2500);
  for (const opt of [
    'bookSheets: true',
    'cellDates: false',
    'cellFormula: false',
    'cellHTML: false',
    'cellStyles: false',
    'cellText: false',
    'cellNF: false',
    'bookVBA: false',
  ]) {
    assert.ok(fnSlice.includes(opt), `Expected "${opt}" in parseDcShipmentFile`);
  }
});

test('parseDcShipmentFile parses in-memory DC workbook cleanly with optimized flags', () => {
  const wb = XLSX.utils.book_new();
  const rows = [
    ['CGY4 Shipment Plan'],
    [''],
    ['Ship Date', 'GPN', 'SHIPPING QTY', 'DN', 'SW', 'Destination country', 'Fowarder', 'CU/NCU'],
    ['2027-01-05', 'GA10869-CA', 1140, '86831707', 'CP4A.261205.008.B2', 'CA', 'DGF', 'CU'],
    ['2027-01-05', 'TOTAL', 1140, '', '', '', '', ''],
    ['2027-01-06', 'GA12136-US', 0, '86831708', '', 'US', 'DSV', 'NCU'],
    ['2027-01-07', 'GA12136-US', 520, '86831709', '', 'US', 'DSV', 'NCU'],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Shipping plan');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  const parsed = parseDcShipmentFile(buf, 'TEST_DC.xlsx');
  assert.equal(parsed.sheetName, 'Shipping plan');
  assert.equal(parsed.headerRow, 3);
  assert.equal(parsed.rows.length, 2); // skipped TOTAL and qty=0
  assert.equal(parsed.rows[0].sku, 'GA10869-CA');
  assert.equal(parsed.rows[0].qty, 1140);
  assert.equal(parsed.rows[0].dn, '86831707');
  assert.equal(parsed.rows[0].shipDate, '2027-01-05');
  assert.equal(parsed.rows[1].sku, 'GA12136-US');
  assert.equal(parsed.rows[1].qty, 520);
});

test('dcShipmentParser.worker.js wraps parseDcShipmentFile and returns ok/error contract', () => {
  assert.match(workerSrc, /import\s*\{\s*parseDcShipmentFile\s*\}\s*from\s*'\.\.\/services\/orderPacking'/);
  assert.match(workerSrc, /self\.postMessage\(\{\s*id,\s*ok:\s*true,\s*result\s*\}\)/);
  assert.match(workerSrc, /ok:\s*false/);
});

test('DcShipmentImportModal parses in Web Worker, preserves raw buffer, cleans up, and locks UI while parsing', () => {
  assert.match(modalSrc, /dcShipmentParser\.worker\.js/);
  assert.match(modalSrc, /const transferableBuffer = entry\.buffer\.slice\(0\);/);
  assert.match(modalSrc, /\[transferableBuffer\]/);
  assert.match(modalSrc, /workerRef\.current\.terminate\(\)/);
  assert.match(modalSrc, /aria-busy=\{parsing\}/);
  assert.match(modalSrc, /disabled=\{parsing\}/);
  assert.match(modalSrc, /op-dc-progress-track/);
  assert.match(modalSrc, /op-dc-progress-bar/);
  assert.match(modalSrc, /Đang xử lý ngầm:/);
});

test('order-packing.css defines smooth indeterminate progress bar and reduced-motion rule', () => {
  for (const token of [
    '.op-dc-modal-box .modal-body > *',
    'flex-shrink: 0;',
    '.op-dc-dropzone.is-parsing',
    '.op-dc-progress-track',
    '.op-dc-progress-bar',
    '@keyframes opDcIndeterminate',
    '@media (max-width: 640px)',
    '@media (max-height: 620px)',
    '@media (prefers-reduced-motion: reduce)',
  ]) {
    assert.ok(cssSrc.includes(token), `Missing "${token}" in order-packing.css`);
  }
});
