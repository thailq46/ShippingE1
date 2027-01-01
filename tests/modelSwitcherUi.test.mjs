import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const SELECT_SRC = fs.readFileSync(
  new URL('../src/components/common/Select.jsx', import.meta.url),
  'utf8',
);
const PAGE_SRC = fs.readFileSync(
  new URL('../src/pages/OrderPackingPage.jsx', import.meta.url),
  'utf8',
);
const OP_CSS = fs.readFileSync(
  new URL('../src/styles/order-packing.css', import.meta.url),
  'utf8',
);
const GLOBAL_CSS = fs.readFileSync(
  new URL('../src/styles/global.css', import.meta.url),
  'utf8',
);

test('Select component supports colored dot indicators in both trigger and dropdown options', () => {
  assert.match(SELECT_SRC, /dot:\s*opt\.dot \|\| ''/);
  const dotOccurrences = SELECT_SRC.match(/className="ui-select-dot"/g) || [];
  assert.equal(dotOccurrences.length, 2, 'Expected ui-select-dot in both trigger and menu option');
  assert.match(GLOBAL_CSS, /\.ui-select-dot\s*\{/);
  assert.match(GLOBAL_CSS, /\.dark \.ui-select-dot\s*\{/);
});

test('OrderPackingPage uses unified custom Select pill switcher (no native <select> tags)', () => {
  assert.doesNotMatch(PAGE_SRC, /<select\b/);
  assert.match(PAGE_SRC, /className="op-model-switcher-pill"/);
  assert.match(PAGE_SRC, /className="op-model-select-trigger is-project"/);
  assert.match(PAGE_SRC, /className="op-model-select-trigger is-model"/);
  assert.match(PAGE_SRC, /dot:\s*m\.color \|\| '#6366f1'/);
  assert.match(PAGE_SRC, /badge:\s*`\$\{\(modelGroups\.byProject\[p\] \|\| \[\]\)\.length\}`/);
});

test('order-packing.css styles unified pill switcher and dark mode skeleton properly', () => {
  assert.match(OP_CSS, /\.op-model-switcher-pill\s*\{/);
  assert.match(OP_CSS, /\.op-model-switcher-divider\s*\{/);
  assert.match(OP_CSS, /\.dark \.op-model-switcher-pill\s*\{/);
  assert.match(OP_CSS, /\.dark \.op-skeleton-bone,/);
});
