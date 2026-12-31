import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';

const pageSrc = fs.readFileSync(
  new URL('../src/pages/OrderPackingPage.jsx', import.meta.url),
  'utf8',
);
const cssSrc = fs.readFileSync(
  new URL('../src/styles/order-packing.css', import.meta.url),
  'utf8',
);

function parseCssRule(selector) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(?:^|\\r?\\n)(?<!,\\r?\\n)${escaped}\\s*\\{([^}]*)\\}`);
  const match = cssSrc.match(re);
  assert.ok(match, `Missing CSS rule for "${selector}"`);
  const body = match[1];
  const getPx = (prop) => {
    const m = body.match(new RegExp(`(?:^|;|\\s)${prop}\\s*:\\s*(\\d+)px`));
    return m ? Number(m[1]) : null;
  };
  const getNum = (prop) => {
    const m = body.match(new RegExp(`(?:^|;|\\s)${prop}\\s*:\\s*(\\d+)`));
    return m ? Number(m[1]) : null;
  };
  return {
    body,
    left: getPx('left'),
    width: getPx('width'),
    minWidth: getPx('min-width'),
    maxWidth: getPx('max-width'),
    zIndex: getNum('z-index'),
  };
}

function extractTableHeaders(tableClass) {
  const escaped = tableClass.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = pageSrc.match(new RegExp(`className=(?:"|\\{\`)op-table ${escaped}`));
  assert.ok(match, `Table "${tableClass}" not found in OrderPackingPage.jsx`);
  const tableStart = match.index;
  const theadSlice = pageSrc.slice(tableStart, pageSrc.indexOf('</thead>', tableStart));
  return [...theadSlice.matchAll(/<th(?:\s+[^>]*)?>([\s\S]*?)<\/th>/g)].map((m) => {
    const raw = m[1].replace(/&apos;/g, "'").replace(/\s+/g, ' ').trim();
    // Normalize PK copy-mode conditional checkbox header back to its display label 'NO'
    if (raw.includes('pkCopyMode') && raw.includes("'NO'")) return 'NO';
    return raw;
  });
}

test('Plan ship preserves original column order for Stack Fixed Columns', () => {
  const headers = extractTableHeaders('op-plan-table');
  assert.deepEqual(headers.slice(0, 10), [
    '#',
    'Key SKU',
    'Week',
    'Ship date',
    'Model',
    'Model+Des',
    'Mã hàng',
    "Q'ty",
    'DN',
    'REMARK',
  ]);
});

test('Check sheet PK preserves original column order for Stack Fixed Columns', () => {
  const headers = extractTableHeaders('op-pk-table');
  assert.deepEqual(headers.slice(0, 9), [
    'NO',
    'Người kiểm tra',
    'Phân loại JP',
    'Ngày',
    'Model',
    'Mã hàng',
    'DN',
    'Thị trường',
    'NCU/CU',
  ]);
});

test('Plan ship sticky geometry: zero gaps and zero overlaps (# + Mã hàng + Q\'ty + DN)', () => {
  const c1 = parseCssRule('.op-plan-table .sticky-col-1');
  const sku = parseCssRule('.op-plan-table .sticky-plan-sku');
  const qty = parseCssRule('.op-plan-table .sticky-plan-qty');
  const dn = parseCssRule('.op-plan-table .sticky-plan-dn');

  assert.equal(c1.width, 42);
  assert.equal(sku.left, c1.width);
  assert.equal(qty.left, sku.left + sku.width);
  assert.equal(dn.left, qty.left + qty.width);
  assert.equal(sku.minWidth, sku.width);
  assert.equal(qty.minWidth, qty.width);
  assert.equal(dn.minWidth, dn.width);
});

test('Check sheet PK sticky geometry: zero gaps and zero overlaps (NO + Mã hàng + DN)', () => {
  const c1 = parseCssRule('.op-pk-table .sticky-col-1');
  const sku = parseCssRule('.op-pk-table .sticky-pk-sku');
  const dn = parseCssRule('.op-pk-table .sticky-pk-dn');

  assert.equal(c1.width, 48);
  assert.equal(sku.left, c1.width);
  assert.equal(dn.left, sku.left + sku.width);
  assert.equal(sku.minWidth, sku.width);
  assert.equal(dn.minWidth, dn.width);
  assert.ok(dn.width >= 130, 'DN column must be wide enough for multi-pallet badge (e.g. 1/6)');
});

test('Z-index layering ensures headers sit above body sticky cells and scrolling cells slide under', () => {
  const planCol1 = parseCssRule('.op-plan-table .sticky-col-1');
  const planCol1Th = parseCssRule('.op-plan-table thead th.sticky-col-1');
  const planStackTh = parseCssRule(
    '.op-plan-table thead th.sticky-plan-sku,\n.op-plan-table thead th.sticky-plan-qty,\n.op-plan-table thead th.sticky-plan-dn',
  );
  const planStackTd = parseCssRule(
    '.op-plan-table tbody td.sticky-plan-sku,\n.op-plan-table tbody td.sticky-plan-qty,\n.op-plan-table tbody td.sticky-plan-dn',
  );

  assert.ok(planCol1Th.zIndex > planStackTh.zIndex);
  assert.ok(planStackTh.zIndex > planCol1.zIndex);
  assert.ok(planCol1.zIndex > planStackTd.zIndex);
  assert.ok(planStackTd.zIndex >= 2);

  const pkCol1 = parseCssRule('.op-pk-table .sticky-col-1');
  const pkCol1Th = parseCssRule('.op-pk-table thead th.sticky-col-1');
  const pkStackTh = parseCssRule(
    '.op-pk-table thead th.sticky-pk-sku,\n.op-pk-table thead th.sticky-pk-dn',
  );
  const pkStackTd = parseCssRule(
    '.op-pk-table tbody td.sticky-pk-sku,\n.op-pk-table tbody td.sticky-pk-dn',
  );

  assert.ok(pkCol1Th.zIndex > pkStackTh.zIndex);
  assert.ok(pkStackTh.zIndex > pkCol1.zIndex);
  assert.ok(pkCol1.zIndex > pkStackTd.zIndex);
  assert.ok(pkStackTd.zIndex >= 2);
});

test('Sticky body cells use opaque backgrounds (no bleed-through) and support dark/hover/missing/grouped states', () => {
  const requiredSelectors = [
    '.op-plan-table tbody td.sticky-plan-dn',
    '.dark .op-plan-table tbody td.sticky-plan-dn',
    '.op-plan-table tbody tr:hover td.sticky-plan-dn',
    '.dark .op-plan-table tbody tr:hover td.sticky-plan-dn',
    '.op-plan-table tbody tr.is-missing td.sticky-plan-dn',
    '.op-pk-table tbody td.sticky-pk-dn',
    '.op-pk-table tbody tr:hover td.sticky-pk-dn',
    '.op-pk-table tbody tr.is-missing td.sticky-pk-dn',
    '.op-pk-table tbody tr.is-pk-grouped td.sticky-pk-dn',
    '.dark .op-pk-table tbody tr.is-pk-grouped td.sticky-pk-dn',
    '.op-pk-table tbody tr.is-pk-grouped:hover td.sticky-pk-dn',
    '.dark .op-pk-table tbody tr.is-pk-grouped:hover td.sticky-pk-dn',
  ];
  for (const sel of requiredSelectors) {
    assert.ok(cssSrc.includes(sel), `Expected CSS selector "${sel}"`);
  }
  const planTdBody = parseCssRule(
    '.op-plan-table tbody td.sticky-plan-sku,\n.op-plan-table tbody td.sticky-plan-qty,\n.op-plan-table tbody td.sticky-plan-dn',
  ).body;
  assert.ok(!planTdBody.includes('rgba(254, 249, 195, 0.28)'), 'Must not use semi-transparent yellow on sticky cells');
  assert.ok(planTdBody.includes('color-mix'), 'Uses opaque color-mix background');
});

test('Divider shadow only activates when table is actually scrolled/stacked', () => {
  assert.ok(cssSrc.includes('.is-plan-stacked .op-plan-table .sticky-plan-dn'));
  assert.ok(cssSrc.includes('.is-pk-stacked .op-pk-table .sticky-pk-dn'));
  assert.ok(pageSrc.includes('is-plan-stacked'));
  assert.ok(pageSrc.includes('is-pk-stacked'));
  assert.ok(pageSrc.includes('planScrolledX'));
  assert.ok(pageSrc.includes('pkScrolledX'));
});

test('OrderPackingPage applies sticky classes to both thead and tbody cells in Plan ship & PK', () => {
  assert.match(pageSrc, /<th className="is-input-col sticky-plan-sku">Mã hàng<\/th>/);
  assert.match(pageSrc, /<th className="is-input-col sticky-plan-qty">Q&apos;ty<\/th>/);
  assert.match(pageSrc, /<th className="is-input-col sticky-plan-dn">DN<\/th>/);
  assert.match(pageSrc, /<td className="mono is-input-cell sticky-plan-sku">/);
  assert.match(pageSrc, /<td className="num is-input-cell sticky-plan-qty">/);
  assert.match(pageSrc, /<td className="mono is-input-cell sticky-plan-dn">/);

  assert.match(pageSrc, /<th className="sticky-pk-sku">Mã hàng<\/th>/);
  assert.match(pageSrc, /<th className="sticky-pk-dn">DN<\/th>/);
  assert.match(pageSrc, /<td className="mono sticky-pk-sku">/);
  assert.match(pageSrc, /<td className="mono sticky-pk-dn">/);
});
