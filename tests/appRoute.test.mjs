import assert from 'node:assert/strict';
import test from 'node:test';
import {
  buildRouteHash,
  buildRouteUrl,
  parseRoute,
} from '../src/utils/appRoute.js';

test('parseRoute resolves root, dashboard, and unknown paths to dashboard', () => {
  assert.deepEqual(parseRoute('/', '', ''), {
    view: 'dashboard',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/dashboard', '', ''), {
    view: 'dashboard',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/unknown', '', ''), {
    view: 'dashboard',
    opTab: 'plan',
  });
});

test('parseRoute resolves clean single-segment paths and query tabs', () => {
  assert.deepEqual(parseRoute('/delivery', '', ''), {
    view: 'delivery',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/order-packing', '', ''), {
    view: 'orderPacking',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/order-packing', '?tab=pk', ''), {
    view: 'orderPacking',
    opTab: 'pk',
  });
  assert.deepEqual(parseRoute('/order-packing', '?tab=summary', ''), {
    view: 'orderPacking',
    opTab: 'summary',
  });
  assert.deepEqual(parseRoute('/order-packing', '?tab=a1', ''), {
    view: 'orderPacking',
    opTab: 'a1',
  });
  assert.deepEqual(parseRoute('/order-packing/pk', '', ''), {
    view: 'orderPacking',
    opTab: 'pk',
  });
  assert.deepEqual(parseRoute('/order-packing', '?tab=invalid', ''), {
    view: 'orderPacking',
    opTab: 'plan',
  });
});

test('parseRoute handles Google Apps Script iframe paths using hash', () => {
  assert.deepEqual(parseRoute('/userCodeAppPanel', '', ''), {
    view: 'dashboard',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/userCodeAppPanel', '', 'order-packing/pk'), {
    view: 'orderPacking',
    opTab: 'pk',
  });
  assert.deepEqual(parseRoute('/macros/s/abc/exec', '', '#/delivery'), {
    view: 'delivery',
    opTab: 'plan',
  });
});

test('buildRouteUrl produces single-segment URLs without hash (base: ./)', () => {
  assert.equal(buildRouteUrl('dashboard'), '/');
  assert.equal(buildRouteUrl('delivery'), '/delivery');
  assert.equal(buildRouteUrl('orderPacking', 'plan'), '/order-packing');
  assert.equal(buildRouteUrl('orderPacking', 'pk'), '/order-packing?tab=pk');
  assert.equal(
    buildRouteUrl('orderPacking', 'summary'),
    '/order-packing?tab=summary',
  );
  assert.equal(buildRouteUrl('orderPacking', 'a1'), '/order-packing?tab=a1');
});

test('buildRouteHash produces Apps Script google.script.history hashes', () => {
  assert.equal(buildRouteHash('dashboard'), '');
  assert.equal(buildRouteHash('delivery'), 'delivery');
  assert.equal(buildRouteHash('orderPacking', 'plan'), 'order-packing');
  assert.equal(buildRouteHash('orderPacking', 'pk'), 'order-packing/pk');
  assert.equal(
    buildRouteHash('orderPacking', 'summary'),
    'order-packing/summary',
  );
  assert.equal(buildRouteHash('orderPacking', 'a1'), 'order-packing/a1');
});
