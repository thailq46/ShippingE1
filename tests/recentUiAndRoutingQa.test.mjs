import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import {
  buildRouteHash,
  buildRouteUrl,
  isAppsScriptEnv,
  normalizeRoute,
  parseRoute,
  readCurrentRoute,
  syncBrowserRoute,
} from '../src/utils/appRoute.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

// Helper: mirror of DcShipmentImportModal's alias prepend + option builder logic
function buildQuickPickOptions(detectedHeaders, currentAliasStr) {
  const existingAliasSet = new Set(
    String(currentAliasStr || '')
      .split(/[,;|\n]/)
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean),
  );
  return detectedHeaders.map((h) => {
    const isAdded = existingAliasSet.has(h.label.toLowerCase());
    return {
      value: `${h.col}::${h.label}`,
      code: h.col,
      text: h.label,
      label: `${h.col} — ${h.label}`,
      badge: isAdded ? 'Đã thêm' : '',
      disabled: isAdded,
    };
  });
}

function appendAlias(currentAliasStr, selectedOptionValue) {
  const sepIdx = String(selectedOptionValue || '').indexOf('::');
  const headerLabel =
    sepIdx >= 0 ? selectedOptionValue.slice(sepIdx + 2) : selectedOptionValue;
  if (!headerLabel) return currentAliasStr;
  const cur = String(currentAliasStr || '').trim();
  const parts = cur
    ? cur
        .split(/[,;|\n]/)
        .map((s) => s.trim())
        .filter(Boolean)
    : [];
  const exists = parts.some(
    (p) => p.toLowerCase() === headerLabel.toLowerCase(),
  );
  return exists ? cur : [headerLabel, ...parts].join(', ');
}

function withMockWindow(mockWin, fn) {
  const prevDescriptor = Object.getOwnPropertyDescriptor(globalThis, 'window');
  Object.defineProperty(globalThis, 'window', {
    value: mockWin,
    configurable: true,
    writable: true,
  });
  try {
    return fn();
  } finally {
    if (prevDescriptor) {
      Object.defineProperty(globalThis, 'window', prevDescriptor);
    } else {
      delete globalThis.window;
    }
  }
}

function createMemoryStorage({throwOnSet = false, throwOnGet = false} = {}) {
  const map = new Map();
  return {
    getItem(k) {
      if (throwOnGet) throw new Error('SecurityError: storage denied');
      return map.has(k) ? map.get(k) : null;
    },
    setItem(k, v) {
      if (throwOnSet) throw new Error('QuotaExceededError');
      map.set(k, String(v));
    },
    _dump() {
      return Object.fromEntries(map.entries());
    },
  };
}

/* ============================================================================
 * 1. CUSTOM SELECT & DC QUICK-PICK DROPDOWN
 * ========================================================================== */

test('Select.jsx supports menuClassName, portal above modal, Escape capture & disabled guard', () => {
  const selectSrc = readText('src/components/common/Select.jsx');
  const globalCss = readText('src/styles/global.css');

  assert.match(selectSrc, /menuClassName = ''/);
  assert.match(selectSrc, /\$\{menuClassName \? ` \$\{menuClassName\}` : ''\}/);
  assert.match(selectSrc, /createPortal\(/);
  assert.match(selectSrc, /if \(!opt \|\| opt\.disabled\) return;/);
  assert.match(selectSrc, /e\.key === 'Escape'/);
  assert.match(selectSrc, /window\.addEventListener\('keydown', handleKey, true\)/);
  assert.match(selectSrc, /e\.stopPropagation\(\)/);

  const modalZ = Number(
    (globalCss.match(/\.modal-backdrop\s*\{[^}]*z-index:\s*(\d+)/s) || [])[1],
  );
  const menuZ = Number(
    (globalCss.match(/\.ui-select-menu\s*\{[^}]*z-index:\s*(\d+)/s) || [])[1],
  );
  assert.ok(modalZ > 0 && menuZ > modalZ, `menu z-index (${menuZ}) must exceed modal (${modalZ})`);
});

test('DcShipmentImportModal uses custom Select only after file upload & has no native <select>', () => {
  const modalSrc = readText('src/components/order-packing/DcShipmentImportModal.jsx');
  const opCss = readText('src/styles/order-packing.css');

  assert.doesNotMatch(modalSrc, /<select\b/);
  assert.match(modalSrc, /import \{Select\} from '\.\.\/common\/Select'/);
  assert.match(modalSrc, /detectedHeadersFromFirstFile\.length > 0/);
  assert.match(modalSrc, /className="op-dc-col-picker-trigger"/);
  assert.match(modalSrc, /menuClassName="op-dc-col-picker-menu"/);
  assert.match(modalSrc, /menuMinWidth=\{280\}/);
  assert.match(modalSrc, /searchable/);
  assert.match(modalSrc, /value:\s*`\$\{h\.col\}::\$\{h\.label\}`/);
  assert.match(modalSrc, /badge:\s*isAdded \? 'Đã thêm' : ''/);
  assert.match(modalSrc, /disabled:\s*isAdded/);

  // CSS rules for trigger + portal menu + compact col badge + disabled state
  assert.match(opCss, /\.ui-select-trigger\.op-dc-col-picker-trigger\s*\{/);
  assert.match(opCss, /\.op-dc-col-picker-menu \.ui-select-code\.is-in-menu\s*\{[^}]*min-width:\s*28px;/s);
  assert.match(opCss, /\.op-dc-col-picker-menu \.ui-select-option:disabled\s*\{/);
  assert.match(opCss, /\.op-dc-col-picker-menu \.ui-select-option:disabled \.ui-select-code\.is-in-menu\s*\{[^}]*var\(--emerald-soft\)/s);
});

test('Quick-pick alias logic prepends, deduplicates case-insensitively, handles :: and duplicates', () => {
  const headers = [
    {col: 'A', label: 'Project'},
    {col: 'B', label: 'Ship Date'},
    {col: 'C', label: 'Pick up date'},
    {col: 'E', label: 'Remark'},
    {col: 'F', label: 'Remark'},
    {col: 'G', label: 'Code::Special'},
  ];

  // Empty field -> inserts single clean value without trailing comma
  assert.equal(appendAlias('', 'B::Ship Date'), 'Ship Date');

  // Existing aliases separated by comma/semicolon/pipe/newline -> prepends to front (highest priority)
  assert.equal(
    appendAlias('Ship Date; Pick up date|Note', 'E::Remark'),
    'Remark, Ship Date, Pick up date, Note',
  );

  // Case-insensitive duplicate is ignored
  assert.equal(
    appendAlias('Ship Date, Pick up date', 'B::ship date'),
    'Ship Date, Pick up date',
  );

  // Label containing `::` is preserved intact
  assert.equal(
    appendAlias('GPN', 'G::Code::Special'),
    'Code::Special, GPN',
  );

  // Empty option value leaves string untouched
  assert.equal(appendAlias('GPN', ''), 'GPN');

  // Option keys stay unique even when Excel has duplicate column headers (E::Remark vs F::Remark)
  const opts = buildQuickPickOptions(headers, 'ship date, REMARK');
  const values = opts.map((o) => o.value);
  assert.equal(new Set(values).size, values.length);
  assert.equal(opts.find((o) => o.code === 'B').disabled, true);
  assert.equal(opts.find((o) => o.code === 'B').badge, 'Đã thêm');
  assert.equal(opts.find((o) => o.code === 'E').disabled, true);
  assert.equal(opts.find((o) => o.code === 'F').disabled, true);
  assert.equal(opts.find((o) => o.code === 'C').disabled, false);
  assert.equal(opts.find((o) => o.code === 'C').badge, '');
});

/* ============================================================================
 * 2. TYPOGRAPHY (INTER + JETBRAINS MONO) & WEIGHT HIERARCHY
 * ========================================================================== */

test('package.json & main.jsx bundle Inter (400-800) and JetBrains Mono (400-700) without Be Vietnam Pro', () => {
  const pkg = JSON.parse(readText('package.json'));
  const mainSrc = readText('src/main.jsx');

  assert.ok(pkg.dependencies['@fontsource/inter']);
  assert.ok(pkg.dependencies['@fontsource/jetbrains-mono']);
  assert.doesNotMatch(mainSrc, /be-vietnam-pro/);

  for (const w of [400, 500, 600, 700, 800]) {
    assert.match(mainSrc, new RegExp(`@fontsource/inter/latin-${w}\\.css`));
    assert.match(mainSrc, new RegExp(`@fontsource/inter/latin-ext-${w}\\.css`));
    assert.match(mainSrc, new RegExp(`@fontsource/inter/vietnamese-${w}\\.css`));
  }
  for (const w of [400, 500, 600, 700]) {
    assert.match(mainSrc, new RegExp(`@fontsource/jetbrains-mono/latin-${w}\\.css`));
    assert.match(mainSrc, new RegExp(`@fontsource/jetbrains-mono/latin-ext-${w}\\.css`));
    assert.match(mainSrc, new RegExp(`@fontsource/jetbrains-mono/vietnamese-${w}\\.css`));
  }
});

test('Font tokens & CSS eliminate hardcoded ui-monospace and keep doc serif intact', () => {
  const tokensCss = readText('src/styles/tokens.css');
  assert.match(tokensCss, /--font-sans:\s*'Inter'/s);
  assert.match(tokensCss, /--font-mono:\s*'JetBrains Mono'/s);
  assert.match(tokensCss, /--font-doc:\s*'Times New Roman'/s);

  const styleDir = path.join(ROOT, 'src/styles');
  for (const file of fs.readdirSync(styleDir)) {
    if (!file.endsWith('.css') || file === 'tokens.css') continue;
    const css = fs.readFileSync(path.join(styleDir, file), 'utf8');
    assert.doesNotMatch(
      css,
      /ui-monospace/,
      `${file} should use var(--font-mono) instead of hardcoded ui-monospace`,
    );
  }
});

test('Plan ship typography enforces weight hierarchy: regular (400) < yellow (600) < Q\'ty (800)', () => {
  const opCss = readText('src/styles/order-packing.css');

  const inputThWeight = Number(
    (opCss.match(/\.op-table thead th\.is-input-col\s*\{[^}]*font-weight:\s*(\d+)/s) || [])[1],
  );
  const inputTdWeight = Number(
    (opCss.match(/\.op-table tbody td\.is-input-cell\s*\{[^}]*font-weight:\s*(\d+)/s) || [])[1],
  );
  const qtyThWeight = Number(
    (opCss.match(/\.op-plan-table thead th\.sticky-plan-qty\s*\{[^}]*font-weight:\s*(\d+)/s) || [])[1],
  );
  const qtyTdMatch = opCss.match(
    /\.op-plan-table tbody td\.sticky-plan-qty,\s*\.op-plan-table tbody td\.sticky-plan-qty strong\s*\{([^}]*)\}/s,
  );
  assert.ok(qtyTdMatch, 'Q\'ty body rule must exist');
  const qtyTdWeight = Number((qtyTdMatch[1].match(/font-weight:\s*(\d+)/) || [])[1]);
  const qtyFontSize = Number((qtyTdMatch[1].match(/font-size:\s*([\d.]+)px/) || [])[1]);

  assert.equal(inputTdWeight, 600);
  assert.equal(inputThWeight, 700);
  assert.equal(qtyThWeight, 800);
  assert.equal(qtyTdWeight, 800);
  assert.ok(qtyTdWeight > inputTdWeight && inputTdWeight > 400);
  assert.ok(qtyFontSize >= 12.5);
  assert.match(qtyTdMatch[1], /font-variant-numeric:\s*tabular-nums/);
  assert.match(opCss, /\.op-table tbody td\.mono\s*\{[^}]*font-family:\s*var\(--font-mono\)/s);
  assert.match(opCss, /\.op-table tbody td\.mono\s*\{[^}]*font-variant-numeric:\s*tabular-nums/s);
});

/* ============================================================================
 * 3. LOGIN MODAL ROLE SELECT
 * ========================================================================== */

test('LoginModal replaces native <select> with styled Select & wide grid column', () => {
  const loginSrc = readText('src/components/modals/LoginModal.jsx');
  const authCss = readText('src/styles/auth.css');

  assert.doesNotMatch(loginSrc, /<select\b/);
  assert.match(loginSrc, /import \{Select\} from '\.\.\/common\/Select'/);
  assert.match(loginSrc, /value:\s*'user',\s*label:\s*'User',\s*dot:\s*'#64748b'/);
  assert.match(loginSrc, /value:\s*'admin',\s*label:\s*'Admin',\s*dot:\s*'#10b981'/);
  assert.match(loginSrc, /searchable=\{false\}/);
  assert.match(loginSrc, /ariaLabel="Quyền tài khoản"/);
  assert.match(loginSrc, /menuMinWidth=\{150\}/);

  assert.match(authCss, /\.auth-create-user-form\s*\{[^}]*grid-template-columns:\s*1fr 1\.2fr 1fr 112px auto;/s);
  assert.match(authCss, /\.auth-create-user-form \.ui-select-trigger\s*\{[^}]*border-radius:\s*var\(--radius-sm\)/s);
  assert.match(authCss, /@media \(max-width: 720px\)\s*\{\s*\.auth-create-user-form\s*\{\s*grid-template-columns:\s*1fr;/s);
});

/* ============================================================================
 * 4. HYBRID URL ROUTING (LOCAL + GOOGLE APPS SCRIPT)
 * ========================================================================== */

test('vite.config.js preserves base: "./" for Apps Script & static compatibility', () => {
  const viteCfg = readText('vite.config.js');
  assert.match(viteCfg, /base:\s*'\.\/'/);
});

test('normalizeRoute & parseRoute handle edge cases, case-insensitivity & injection strings', () => {
  assert.deepEqual(normalizeRoute('bogus', 'bogus'), {view: 'dashboard', opTab: 'plan'});
  assert.deepEqual(normalizeRoute('orderPacking', 'pk'), {view: 'orderPacking', opTab: 'pk'});
  assert.deepEqual(normalizeRoute('delivery', 'a1'), {view: 'delivery', opTab: 'a1'});

  // Trailing slashes, uppercase, extra params
  assert.deepEqual(parseRoute('/ORDER-PACKING/', '?foo=1&tab=SUMMARY', ''), {
    view: 'orderPacking',
    opTab: 'summary',
  });
  assert.deepEqual(parseRoute('/', '?view=delivery', ''), {
    view: 'delivery',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/', '?view=order-packing&tab=a1', ''), {
    view: 'orderPacking',
    opTab: 'a1',
  });

  // Subpath hosting fallback
  assert.deepEqual(parseRoute('/DeliveryV2/order-packing', '', ''), {
    view: 'orderPacking',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/DeliveryV2/delivery/', '', ''), {
    view: 'delivery',
    opTab: 'plan',
  });

  // Malicious / malformed input
  assert.deepEqual(parseRoute('/<script>alert(1)</script>', '', ''), {
    view: 'dashboard',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('/order-packing/../../admin', '', ''), {
    view: 'orderPacking',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('', '', '#/<img src=x onerror=alert(1)>'), {
    view: 'dashboard',
    opTab: 'plan',
  });
  assert.deepEqual(parseRoute('', '', ''), {view: 'dashboard', opTab: 'plan'});

  // Every buildRouteUrl result is at most 1 path segment (never breaks `base: './'`)
  for (const v of ['dashboard', 'delivery', 'orderPacking']) {
    for (const t of ['plan', 'pk', 'summary', 'a1']) {
      const url = buildRouteUrl(v, t);
      const pathOnly = url.split('?')[0];
      assert.ok(pathOnly.startsWith('/'));
      assert.equal(pathOnly.slice(1).includes('/'), false, `Nested path detected: ${url}`);
    }
  }
});

test('isAppsScriptEnv accurately distinguishes localhost vs Apps Script iframe', () => {
  assert.equal(isAppsScriptEnv(), false); // Node env (no window)

  withMockWindow({location: {hostname: 'localhost', pathname: '/order-packing'}}, () => {
    assert.equal(isAppsScriptEnv(), false);
  });
  withMockWindow({location: {hostname: 'delivery.internal.vn', pathname: '/'}}, () => {
    assert.equal(isAppsScriptEnv(), false);
  });
  withMockWindow({location: {hostname: 'n-abc-0lu-script.googleusercontent.com', pathname: '/userCodeAppPanel'}}, () => {
    assert.equal(isAppsScriptEnv(), true);
  });
  withMockWindow({location: {hostname: 'script.google.com', pathname: '/macros/s/123/exec'}}, () => {
    assert.equal(isAppsScriptEnv(), true);
  });
  withMockWindow({location: {hostname: 'localhost', pathname: '/userCodeAppPanel'}}, () => {
    assert.equal(isAppsScriptEnv(), true);
  });
  withMockWindow({location: {hostname: 'localhost', pathname: '/'}, google: {script: {history: {}}}}, () => {
    assert.equal(isAppsScriptEnv(), true);
  });
  withMockWindow({location: {hostname: 'localhost', pathname: '/'}, google: {script: {run: {}}}}, () => {
    assert.equal(isAppsScriptEnv(), true);
  });
});

test('syncBrowserRoute & readCurrentRoute on localhost: pushState, replaceState, dedup & SecurityError resilience', () => {
  const historyCalls = [];
  const storage = createMemoryStorage();
  const mockWin = {
    location: {hostname: 'localhost', pathname: '/', search: '', hash: ''},
    localStorage: storage,
    history: {
      pushState: (_s, _t, url) => {
        historyCalls.push({op: 'push', url});
        const [p, s] = url.split('?');
        mockWin.location.pathname = p;
        mockWin.location.search = s ? `?${s}` : '';
        mockWin.location.hash = '';
      },
      replaceState: (_s, _t, url) => {
        historyCalls.push({op: 'replace', url});
        const [p, s] = url.split('?');
        mockWin.location.pathname = p;
        mockWin.location.search = s ? `?${s}` : '';
        mockWin.location.hash = '';
      },
    },
  };

  withMockWindow(mockWin, () => {
    syncBrowserRoute('orderPacking', 'plan');
    assert.deepEqual(historyCalls.at(-1), {op: 'push', url: '/order-packing'});
    assert.deepEqual(readCurrentRoute(), {view: 'orderPacking', opTab: 'plan'});

    // Duplicate push is skipped
    const countBefore = historyCalls.length;
    syncBrowserRoute('orderPacking', 'plan');
    assert.equal(historyCalls.length, countBefore);

    // Tab change uses replaceState
    syncBrowserRoute('orderPacking', 'pk', {replace: true});
    assert.deepEqual(historyCalls.at(-1), {op: 'replace', url: '/order-packing?tab=pk'});
    assert.deepEqual(readCurrentRoute(), {view: 'orderPacking', opTab: 'pk'});

    // Legacy hash clears cleanly on sync
    mockWin.location.hash = '#/order-packing/a1';
    syncBrowserRoute('orderPacking', 'a1', {replace: true});
    assert.equal(mockWin.location.hash, '');
    assert.equal(mockWin.location.search, '?tab=a1');

    // Storage saved correctly
    assert.deepEqual(JSON.parse(storage.getItem('deliveryhub_route_v1')), {
      view: 'orderPacking',
      opTab: 'a1',
    });
  });

  // Resilience when history.pushState and localStorage throw SecurityError / QuotaExceeded
  const hostileWin = {
    location: {hostname: 'localhost', pathname: '/', search: '', hash: ''},
    localStorage: createMemoryStorage({throwOnSet: true, throwOnGet: true}),
    history: {
      pushState() {
        throw new Error('SecurityError');
      },
      replaceState() {
        throw new Error('SecurityError');
      },
    },
  };
  withMockWindow(hostileWin, () => {
    assert.doesNotThrow(() => syncBrowserRoute('delivery', 'plan'));
    assert.deepEqual(readCurrentRoute(), {view: 'dashboard', opTab: 'plan'});
  });
});

test('syncBrowserRoute & readCurrentRoute on Apps Script: uses google.script.history, never pushState, falls back to localStorage', () => {
  const gasCalls = [];
  let nativePushCalled = false;
  const storage = createMemoryStorage();

  const gasWin = {
    location: {
      hostname: 'n-test-0lu-script.googleusercontent.com',
      pathname: '/userCodeAppPanel',
      search: '',
      hash: '',
    },
    localStorage: storage,
    history: {
      pushState() {
        nativePushCalled = true;
      },
      replaceState() {
        nativePushCalled = true;
      },
    },
    google: {
      script: {
        history: {
          push: (state, params, hash) => gasCalls.push({op: 'push', state, params, hash}),
          replace: (state, params, hash) => gasCalls.push({op: 'replace', state, params, hash}),
        },
      },
    },
  };

  withMockWindow(gasWin, () => {
    syncBrowserRoute('orderPacking', 'plan');
    assert.equal(nativePushCalled, false);
    assert.deepEqual(gasCalls.at(-1), {
      op: 'push',
      state: {view: 'orderPacking', opTab: 'plan'},
      params: {},
      hash: 'order-packing',
    });

    syncBrowserRoute('orderPacking', 'summary', {replace: true});
    assert.equal(nativePushCalled, false);
    assert.deepEqual(gasCalls.at(-1), {
      op: 'replace',
      state: {view: 'orderPacking', opTab: 'summary'},
      params: {},
      hash: 'order-packing/summary',
    });

    // Simulate reload on fresh iframe without hash -> restores from localStorage!
    assert.deepEqual(readCurrentRoute(), {view: 'orderPacking', opTab: 'summary'});

    // Corrupt localStorage JSON does not crash
    storage.setItem('deliveryhub_route_v1', '{not valid json');
    assert.deepEqual(readCurrentRoute(), {view: 'dashboard', opTab: 'plan'});

    // Explicit URL hash overrides localStorage
    gasWin.location.hash = '#delivery';
    assert.deepEqual(readCurrentRoute(), {view: 'delivery', opTab: 'plan'});
  });

  // Fallback to window.location.hash when google.script.history is absent inside iframe
  const iframeNoGasHistory = {
    location: {
      hostname: 'n-test-0lu-script.googleusercontent.com',
      pathname: '/userCodeAppPanel',
      search: '',
      hash: '',
    },
    localStorage: createMemoryStorage(),
    history: {
      pushState() {
        nativePushCalled = true;
      },
    },
  };
  withMockWindow(iframeNoGasHistory, () => {
    syncBrowserRoute('orderPacking', 'a1');
    assert.equal(nativePushCalled, false);
    assert.equal(iframeNoGasHistory.location.hash, '#/order-packing/a1');
    assert.equal(buildRouteHash('orderPacking', 'a1'), 'order-packing/a1');
  });
});

test('App.jsx & OrderPackingPage.jsx properly wire controlled tab routing and GAS listeners', () => {
  const appSrc = readText('src/App.jsx');
  const pageSrc = readText('src/pages/OrderPackingPage.jsx');

  assert.match(appSrc, /useState\(\(\) => readCurrentRoute\(\)\)/);
  assert.match(appSrc, /gasUrl\?\.getLocation/);
  assert.match(appSrc, /gasHistory\?\.setChangeHandler/);
  assert.match(appSrc, /window\.addEventListener\('hashchange', syncFromUrl\)/);
  assert.match(appSrc, /window\.addEventListener\('popstate', syncFromUrl\)/);
  assert.match(appSrc, /window\.removeEventListener\('hashchange', syncFromUrl\)/);
  assert.match(appSrc, /window\.removeEventListener\('popstate', syncFromUrl\)/);
  assert.match(appSrc, /activeTab=\{opTab\}/);
  assert.match(appSrc, /onTabChange=\{handleOpTabChange\}/);

  assert.match(pageSrc, /activeTab: controlledTab/);
  assert.match(pageSrc, /const activeTab = controlledTab \?\? internalTab;/);
});
