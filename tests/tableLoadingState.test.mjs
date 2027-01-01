import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const PAGE_SRC = fs.readFileSync(
  new URL('../src/pages/OrderPackingPage.jsx', import.meta.url),
  'utf8',
);
const CSS_SRC = fs.readFileSync(
  new URL('../src/styles/order-packing.css', import.meta.url),
  'utf8',
);

test('TableLoadingSkeleton has proper accessibility attributes and shimmer rows (no DC button)', () => {
  const start = PAGE_SRC.indexOf('function TableLoadingSkeleton(');
  const end = PAGE_SRC.indexOf('export function OrderPackingPage(');
  assert.ok(start > -1 && end > start, 'TableLoadingSkeleton component must exist');
  const block = PAGE_SRC.slice(start, end);

  assert.match(block, /role="status"/);
  assert.match(block, /aria-live="polite"/);
  assert.match(block, /aria-busy="true"/);
  assert.match(block, /op-table-skeleton-bar/);
  assert.match(block, /op-skeleton-bone/);
  assert.match(block, /op-spin/);
  assert.doesNotMatch(block, /Làm từ file DC/);
  assert.doesNotMatch(block, /Chưa có dữ liệu/);
});

test('Plan/PK/Summary empty state hides dropzone and Làm từ file DC button while syncing', () => {
  const anchor = PAGE_SRC.indexOf('Loading Skeleton or Empty State when no Plan ship data');
  const tab1 = PAGE_SRC.indexOf('TAB 1: PLAN SHIP');
  assert.ok(anchor > -1 && tab1 > anchor);
  const block = PAGE_SRC.slice(anchor, tab1);

  assert.match(block, /store\.planRows\.length === 0/);
  assert.match(block, /store\.isSyncing \|\| store\.syncStatus === 'syncing' \?\s*\(\s*<TableLoadingSkeleton/);
  assert.match(block, /formatModelBadgeLabel\(store\.activeModel\)/);
  assert.match(block, /\) : \(\s*<div className="op-dropzone">/);
});

test('Master A1 tab shows compact TableLoadingSkeleton while syncing and op-empty otherwise', () => {
  const start = PAGE_SRC.indexOf('TAB 4: MASTER A1');
  assert.ok(start > -1);
  const block = PAGE_SRC.slice(start, start + 2200);

  assert.match(block, /store\.a1Rows\.length === 0 \?/);
  assert.match(block, /store\.isSyncing \|\| store\.syncStatus === 'syncing' \?\s*\(\s*<TableLoadingSkeleton[\s\S]*?compact/);
  assert.match(block, /\) : \(\s*<div className="op-empty">/);
});

test('All 4 table panels render top indeterminate loading bar when refreshing with existing rows', () => {
  const matches = PAGE_SRC.match(/op-panel-loading-bar/g) || [];
  assert.equal(matches.length, 4, 'Expected op-panel-loading-bar in plan, pk, summary, and a1 panels');
});

test('order-packing.css defines shimmer animation, dark mode, responsive grid, and reduced-motion', () => {
  assert.match(CSS_SRC, /\.op-table-skeleton\s*\{/);
  assert.match(CSS_SRC, /\.op-panel-loading-bar\s*\{/);
  assert.match(CSS_SRC, /@keyframes opSkeletonShimmer/);
  assert.match(CSS_SRC, /\.dark \.op-skeleton-bone/);
  assert.match(CSS_SRC, /\.op-skeleton-bone,[\s\S]*?animation:\s*none;/);
});
