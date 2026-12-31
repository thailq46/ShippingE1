import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import {
  MULTI_PALLET_COLORS,
  buildMultiPalletColorMap,
} from '../src/services/orderPacking.js';
import {
  PK_COPY_COLUMNS,
  buildPkCopyPayload,
  escapeHtmlCell,
  getPkCopyRowCells,
  getPkSelectionState,
  resolvePkRowBgColor,
  sanitizeTsvCell,
  toggleAllPkSelection,
} from '../src/utils/pkCopyHelpers.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const pageSrc = fs.readFileSync(
  path.join(rootDir, 'src/pages/OrderPackingPage.jsx'),
  'utf8',
);
const cssSrc = fs.readFileSync(
  path.join(rootDir, 'src/styles/order-packing.css'),
  'utf8',
);

const sampleRows = [
  {
    id: 'pk_1',
    no: 19,
    checker: 'Nguyen A',
    boxPerLayerJp: 38,
    shipDate: '2026-11-07',
    model: 'CGY4',
    sku: 'GA12136-CA',
    dn: '86811504',
    palletIndex: 1,
    palletTotalOfDn: 1,
    country: 'CA',
    ncuCu: 'CU',
    remark: '',
    isFullPallet: false,
    ct: 10,
    forwarder: 'DHL Express',
    palletQty: 10,
    emptyBoxes: 0,
    filledBoxes: 1,
    totalBoxes: 1,
    missingMaster: false,
  },
  {
    id: 'pk_2',
    no: 25,
    checker: '',
    boxPerLayerJp: 38,
    shipDate: '2026-11-07',
    model: 'CGY4',
    sku: 'GA12136-IN',
    dn: '86811524',
    palletIndex: 1,
    palletTotalOfDn: 2,
    country: 'IN',
    ncuCu: 'CU',
    remark: 'CP4A.261205.008.B2',
    isFullPallet: false,
    ct: 10,
    forwarder: 'DGF',
    palletQty: 10,
    emptyBoxes: 37,
    filledBoxes: 1,
    totalBoxes: 38,
    missingMaster: false,
  },
  {
    id: 'pk_3',
    no: 26,
    checker: '',
    boxPerLayerJp: 38,
    shipDate: '2026-11-07',
    model: 'CGY4',
    sku: 'GA12136-IN',
    dn: '86811524',
    palletIndex: 2,
    palletTotalOfDn: 2,
    country: 'IN',
    ncuCu: 'CU',
    remark: 'CP4A.261205.008.B2',
    isFullPallet: true,
    ct: 10,
    forwarder: 'DGF',
    palletQty: 1140,
    emptyBoxes: 0,
    filledBoxes: 114,
    totalBoxes: 114,
    missingMaster: false,
  },
  {
    id: 'pk_4',
    no: 27,
    checker: '',
    boxPerLayerJp: '',
    shipDate: '2026-11-07',
    model: 'CGY4',
    sku: 'MISSING<SKU>',
    dn: '86899999',
    palletIndex: 1,
    palletTotalOfDn: 1,
    country: 'US',
    ncuCu: 'NCU',
    remark: 'A\tB\nC',
    isFullPallet: false,
    ct: 0,
    forwarder: 'DSV',
    palletQty: 50,
    emptyBoxes: 0,
    filledBoxes: 5,
    totalBoxes: 5,
    missingMaster: true,
  },
];

test('PK_COPY_COLUMNS starts from Ngày and excludes NO, Người kiểm tra, Phân loại JP', () => {
  assert.deepEqual(PK_COPY_COLUMNS, [
    'Ngày',
    'Model',
    'Mã hàng',
    'DN',
    'Thị trường',
    'NCU/CU',
    'Remark',
    'LAYER',
    'Type (CT)',
    'Forwarder',
    'SL Pallet (O)',
    'Hộp trống (P)',
    'Hộp có hàng (Q)',
    'Tổng hộp (R)',
  ]);
  assert.ok(!PK_COPY_COLUMNS.includes('NO'));
  assert.ok(!PK_COPY_COLUMNS.includes('Người kiểm tra'));
  assert.ok(!PK_COPY_COLUMNS.includes('Phân loại JP'));
});

test('getPkCopyRowCells formats dates, DN without badge, LAYER as "-" / "Non Full Pallet", and numeric totals', () => {
  const nonFullCells = getPkCopyRowCells(sampleRows[1]);
  assert.equal(nonFullCells.length, 14);
  assert.equal(nonFullCells[0].value, '07/11/2026');
  assert.equal(nonFullCells[1].value, 'CGY4');
  assert.equal(nonFullCells[2].value, 'GA12136-IN');
  assert.equal(nonFullCells[3].value, '86811524'); // no "1/2" badge
  assert.equal(nonFullCells[3].isText, true);
  assert.equal(nonFullCells[7].value, 'Non Full Pallet');
  assert.equal(nonFullCells[10].value, 10);
  assert.equal(nonFullCells[11].value, 37);

  const fullCells = getPkCopyRowCells(sampleRows[2]);
  assert.equal(fullCells[7].value, '-'); // Full pallet matches Google Sheet convention
  assert.equal(fullCells[10].value, 1140);
  assert.equal(fullCells[13].value, 114);
});

test('resolvePkRowBgColor preserves exact multi-pallet group colors and missing Master A1 highlight', () => {
  const colorMap = buildMultiPalletColorMap(sampleRows, { startIndex: 0 });
  assert.equal(resolvePkRowBgColor(sampleRows[0], colorMap), ''); // single pallet
  assert.equal(resolvePkRowBgColor(sampleRows[1], colorMap), MULTI_PALLET_COLORS[0]);
  assert.equal(resolvePkRowBgColor(sampleRows[2], colorMap), MULTI_PALLET_COLORS[0]);
  assert.equal(resolvePkRowBgColor(sampleRows[3], colorMap), '#FEE2E2'); // missing master
});

test('buildPkCopyPayload embeds exact pallet colors in HTML table, escapes HTML, and produces valid TSV', () => {
  const colorMap = buildMultiPalletColorMap(sampleRows, { startIndex: 0 });
  const payload = buildPkCopyPayload(sampleRows, colorMap);

  assert.equal(payload.rowCount, 4);
  assert.equal(payload.colCount, 14);
  assert.match(payload.html, /^<table border="1"[^>]*><tbody>.*<\/tbody><\/table>$/);

  const trMatches = payload.html.match(/<tr>[\s\S]*?<\/tr>/g) || [];
  assert.equal(trMatches.length, 4);

  // Single pallet row has no group background
  assert.doesNotMatch(trMatches[0], /background-color:/);

  // Paired multi-pallet rows (pk_2 & pk_3) carry exact inline background-color AND bgcolor attribute
  const expectedHex = MULTI_PALLET_COLORS[0];
  assert.ok(trMatches[1].includes(`background-color:${expectedHex}`));
  assert.ok(trMatches[1].includes(`bgcolor="${expectedHex}"`));
  assert.ok(trMatches[2].includes(`background-color:${expectedHex}`));
  assert.ok(trMatches[2].includes(`bgcolor="${expectedHex}"`));
  assert.ok(trMatches[1].includes("mso-number-format:'\\@'"));
  assert.ok(trMatches[1].includes('Non Full Pallet'));
  assert.ok(trMatches[2].includes('>-<'));

  // Missing master row uses error tint and escapes HTML tags in SKU
  assert.ok(trMatches[3].includes('background-color:#FEE2E2'));
  assert.ok(trMatches[3].includes('MISSING&lt;SKU&gt;'));
  assert.ok(!trMatches[3].includes('MISSING<SKU>'));

  // TSV sanitizes tabs/newlines inside remark so columns never shift
  const tsvLines = payload.tsv.split('\n');
  assert.equal(tsvLines.length, 4);
  for (const line of tsvLines) {
    assert.equal(line.split('\t').length, 14);
  }
  assert.equal(tsvLines[3].split('\t')[6], 'A B C');

  assert.equal(escapeHtmlCell(`a&b<c>d"e'f`), 'a&amp;b&lt;c&gt;d&quot;e&#39;f');
  assert.equal(sanitizeTsvCell(' x\ty\r\nz '), 'x y z');
});

test('Selection state & Select-All toggle work across filtered subsets without losing unselected order', () => {
  const filtered = sampleRows.slice(0, 3);
  const empty = getPkSelectionState(new Set(), filtered);
  assert.equal(empty.selectedCount, 0);
  assert.equal(empty.allSelected, false);
  assert.equal(empty.someSelected, false);

  // Partial selection -> indeterminate
  const partial = getPkSelectionState(new Set(['pk_2']), filtered);
  assert.equal(partial.selectedCount, 1);
  assert.equal(partial.allSelected, false);
  assert.equal(partial.someSelected, true);

  // Clicking header checkbox when partially selected selects ALL filtered rows
  const allSet = toggleAllPkSelection(new Set(['pk_2']), filtered);
  const allState = getPkSelectionState(allSet, filtered);
  assert.equal(allState.selectedCount, 3);
  assert.equal(allState.allSelected, true);
  assert.equal(allState.someSelected, false);
  assert.deepEqual(
    allState.selectedRows.map((r) => r.id),
    ['pk_1', 'pk_2', 'pk_3'],
  );

  // Clicking header checkbox when all selected clears all filtered rows
  const clearedSet = toggleAllPkSelection(allSet, filtered);
  assert.equal(getPkSelectionState(clearedSet, filtered).selectedCount, 0);

  // Hidden row selection outside filtered subset does NOT leak into selectedRows
  const mixedSet = new Set(['pk_1', 'pk_4']);
  const filteredState = getPkSelectionState(mixedSet, filtered);
  assert.deepEqual(
    filteredState.selectedRows.map((r) => r.id),
    ['pk_1'],
  );
  // Toggling all clears only filtered rows while leaving unrelated id untouched
  const afterToggleAllOn = toggleAllPkSelection(mixedSet, filtered);
  const afterToggleAllOff = toggleAllPkSelection(afterToggleAllOn, filtered);
  assert.equal(afterToggleAllOff.has('pk_1'), false);
  assert.equal(afterToggleAllOff.has('pk_4'), true);
});

test('OrderPackingPage wires Copy mode ONLY in Check sheet PK (not Plan ship) with checkbox header and CSS', () => {
  const copyBtnMatches = pageSrc.match(/Chế độ Copy/g) || [];
  assert.equal(copyBtnMatches.length, 1, 'Chế độ Copy button must appear exactly once (in Check sheet PK)');

  assert.match(pageSrc, /aria-label="Chọn tất cả pallet đang lọc"/);
  assert.match(pageSrc, /indeterminate = pkCopyMode && pkSelection\.someSelected/);
  assert.match(pageSrc, /buildPkCopyPayload\(pkSelection\.selectedRows,\s*pkGroupColorMap\)/);
  assert.match(pageSrc, /writeRichTableToClipboard\(payload\)/);
  assert.match(cssSrc, /\.op-pk-checkbox/);
  assert.match(cssSrc, /\.op-pk-table\.is-copy-mode tbody tr\.is-copy-selected/);
});
