import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import {
  trimCollapseText,
  validateAndNormalizePlanRowInput,
} from '../src/services/orderPacking.js';

const existingDnSet = new Set(['86831750']);

test('Valid plan row trims leading/trailing spaces, NBSP, tab, newline & comma qty', () => {
  const res = validateAndNormalizePlanRowInput(
    {
      shipDate: ' 2027-01-09 ',
      sku: '  \u00A0ga11760-gb\t\n ',
      qty: ' 1,420 ',
      dn: '  86839999  ',
      country: '  nl ',
      forwarder: '  DHL   Express  ',
      ncuCu: ' cu ',
      remark: '  Batch\t12   OK  ',
    },
    { existingDnSet },
  );
  assert.equal(res.ok, true);
  assert.equal(res.value.shipDate, '2027-01-09');
  assert.equal(res.value.sku, 'GA11760-GB');
  assert.equal(res.value.qty, 1420);
  assert.equal(res.value.dn, '86839999');
  assert.equal(res.value.country, 'NL');
  assert.equal(res.value.forwarder, 'DHL Express');
  assert.equal(res.value.ncuCu, 'CU');
  assert.equal(res.value.remark, 'Batch 12 OK');
});

test('Date edge cases (empty, invalid calendar, DD/MM/YYYY, out-of-range year)', () => {
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '   ', sku: 'GA1', qty: '10' }).errors.shipDate);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2026-02-31', sku: 'GA1', qty: '10' }).errors.shipDate);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '1999-12-31', sku: 'GA1', qty: '10' }).errors.shipDate);
  assert.equal(validateAndNormalizePlanRowInput({ shipDate: '09/01/2027', sku: 'GA1', qty: '10' }).value.shipDate, '2027-01-09');
});

test('SKU edge cases (blank, formula injection, symbol-only, TOTAL/TỔNG, >80 chars)', () => {
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: ' \u00A0\t ', qty: '10' }).errors.sku);
  for (const bad of ['=SUM(A1)', '+1+1', '-CMD', '@evil', '---', 'Total', 'TỔNG', 'A'.repeat(81)]) {
    assert.ok(
      validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: bad, qty: '10' }).errors.sku,
      `Expected error for SKU "${bad}"`,
    );
  }
});

test('Quantity edge cases', () => {
  for (const bad of ['', '   ', '0', '-5', '12.5', '10abc', 'NaN', 'Infinity', '99999999']) {
    assert.ok(
      validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: bad }).errors.qty,
      `Expected error for qty "${bad}"`,
    );
  }
  assert.equal(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: ' 1 500 ' }).value.qty, 1500);
});

test('DN validation and duplicate/empty warnings', () => {
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', dn: '000' }).errors.dn);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', dn: '8683 1750' }).errors.dn);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', dn: '=1+1' }).errors.dn);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', dn: ' 86831750 ' }, { existingDnSet }).warnings.dn);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', dn: '   ' }).warnings.dn);
});

test('Optional fields & trimCollapseText', () => {
  assert.equal(trimCollapseText(' \u00A0 hello\t\r\n  world \u00A0 '), 'hello world');
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', ncuCu: 'XYZ' }).errors.ncuCu);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', remark: '=HACK' }).errors.remark);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', country: '+US' }).errors.country);
  assert.ok(validateAndNormalizePlanRowInput({ shipDate: '2027-01-09', sku: 'GA1', qty: '10', forwarder: '@DHL' }).errors.forwarder);
});

test('OrderPacking.gs findLastDataRowByCols ignores whitespace/NBSP (440 -> 441)', () => {
  const gsCode = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');
  const { cleanCellText, hasMeaningfulValue, findLastDataRowByCols } = new Function(
    'return (function() {' +
      gsCode.match(/function cleanCellText[\s\S]*?function findLastDataRowByCols[\s\S]*?\n\}/)[0] +
      '; return { cleanCellText, hasMeaningfulValue, findLastDataRowByCols }; })();',
  )();

  const rows = [];
  for (let r = 1; r <= 445; r++) {
    const arr = new Array(12).fill('');
    if (r <= 2) arr[7] = 'Header';
    else if (r <= 440) { arr[7] = `SKU-${r}`; arr[8] = 100; arr[9] = 86800000 + r; }
    else if (r === 441) { arr[7] = '   '; arr[8] = '\u00A0'; arr[9] = ''; }
    rows.push(arr);
  }
  const mockSheet = {
    getLastRow: () => rows.length,
    getRange: (sR, sC, nR, nC) => ({
      getValues: () => rows.slice(sR - 1, sR - 1 + nR).map((row) => row.slice(sC - 1, sC - 1 + nC)),
    }),
  };

  assert.equal(hasMeaningfulValue('   '), false);
  assert.equal(hasMeaningfulValue('\u00A0\t'), false);
  assert.equal(hasMeaningfulValue(0), true);
  assert.equal(cleanCellText('  GA1 \u00A0 '), 'GA1');
  assert.equal(findLastDataRowByCols(mockSheet, [8, 9, 10], 3), 440);
});

test('3 concurrent appends with mutex produce rows 441, 442, 443 with zero overwrite', async () => {
  const gsCode = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');
  const { findLastDataRowByCols } = new Function(
    'return (function() {' +
      gsCode.match(/function cleanCellText[\s\S]*?function findLastDataRowByCols[\s\S]*?\n\}/)[0] +
      '; return { findLastDataRowByCols }; })();',
  )();

  const rows = Array.from({ length: 440 }, (_, i) => {
    const arr = new Array(12).fill('');
    arr[7] = i < 2 ? 'Header' : `SKU-${i + 1}`;
    return arr;
  });
  const mockSheet = {
    getLastRow: () => rows.length,
    getRange: (sR, sC, nR, nC) => ({
      getValues: () => rows.slice(sR - 1, sR - 1 + nR).map((row) => row.slice(sC - 1, sC - 1 + nC)),
    }),
  };

  let mutex = Promise.resolve();
  const appendSimulated = (sku) => {
    const task = mutex.then(async () => {
      await new Promise((r) => setTimeout(r, Math.floor(Math.random() * 15)));
      const target = findLastDataRowByCols(mockSheet, [8, 9, 10], 3) + 1;
      const newRow = new Array(12).fill('');
      newRow[7] = sku;
      newRow[8] = 100;
      rows[target - 1] = newRow;
      return target;
    });
    mutex = task.catch(() => {});
    return task;
  };

  const targets = (await Promise.all([appendSimulated('A'), appendSimulated('B'), appendSimulated('C')])).sort((a, b) => a - b);
  assert.deepEqual(targets, [441, 442, 443]);
  assert.equal(new Set([rows[440][7], rows[441][7], rows[442][7]]).size, 3);
});
