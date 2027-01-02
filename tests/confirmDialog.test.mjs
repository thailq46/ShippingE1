import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';

const rootDir = path.resolve(import.meta.dirname, '..');
const srcDir = path.join(rootDir, 'src');

const dialogSrc = fs.readFileSync(
  path.join(srcDir, 'components/common/ConfirmDialog.jsx'),
  'utf8',
);
const cssSrc = fs.readFileSync(
  path.join(srcDir, 'styles/confirm-dialog.css'),
  'utf8',
);
const mainSrc = fs.readFileSync(path.join(srcDir, 'main.jsx'), 'utf8');
const templateModalSrc = fs.readFileSync(
  path.join(srcDir, 'components/modals/TemplateModal.jsx'),
  'utf8',
);
const deliveryPageSrc = fs.readFileSync(
  path.join(srcDir, 'pages/DeliveryPage.jsx'),
  'utf8',
);
const orderPackingSrc = fs.readFileSync(
  path.join(srcDir, 'pages/OrderPackingPage.jsx'),
  'utf8',
);

function loadPureConfirmHelpers() {
  const startIdx = dialogSrc.indexOf('const VARIANT_META = {');
  const endIdx = dialogSrc.indexOf('const EXIT_ANIMATION_MS =');
  assert.ok(startIdx !== -1 && endIdx > startIdx, 'Could not locate pure helpers in ConfirmDialog.jsx');

  const snippet = dialogSrc
    .slice(startIdx, endIdx)
    .replace(/\bexport\s+function\b/g, 'function');

  const sandbox = {
    Trash2: 'Trash2Icon',
    AlertTriangle: 'AlertTriangleIcon',
    Info: 'InfoIcon',
  };
  vm.createContext(sandbox);
  vm.runInContext(
    `${snippet}\n;globalThis.__exports = { VARIANT_META, normalizeConfirmOptions, createConfirmQueue };`,
    sandbox,
  );
  return sandbox.__exports;
}

const { normalizeConfirmOptions, createConfirmQueue } = loadPureConfirmHelpers();

function listSourceFiles(dir) {
  const out = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...listSourceFiles(full));
    } else if (/\.(js|jsx|ts|tsx|mjs)$/.test(entry.name)) {
      out.push(full);
    }
  }
  return out;
}

test('No native window.confirm, window.alert, or window.prompt calls remain in src/', () => {
  const files = listSourceFiles(srcDir);
  assert.ok(files.length > 0, 'Expected source files under src/');

  const violations = [];
  for (const file of files) {
    const rel = path.relative(rootDir, file).replace(/\\/g, '/');
    const content = fs.readFileSync(file, 'utf8');
    // Strip single-line and block comments so comment mentions do not false-positive
    const codeOnly = content
      .replace(/\/\*[\s\S]*?\*\//g, '')
      .replace(/\/\/.*$/gm, '');

    if (/\bwindow\.(confirm|alert|prompt)\s*\(/.test(codeOnly)) {
      violations.push(`${rel}: contains window.confirm/alert/prompt`);
    }
    if (/(?<![.\w])(alert|prompt)\s*\(/.test(codeOnly)) {
      violations.push(`${rel}: contains native alert()/prompt()`);
    }
    // Any confirm(...) call must be awaited (except useConfirm or inside ConfirmProvider return)
    const confirmMatches = codeOnly.matchAll(/(?<![.\w])confirm\s*\(/g);
    for (const m of confirmMatches) {
      const before = codeOnly.slice(Math.max(0, m.index - 16), m.index);
      if (!/\bawait\s+$/.test(before)) {
        violations.push(`${rel}: non-awaited confirm() near "${before.trim()}confirm("`);
      }
    }
  }

  assert.deepEqual(violations, []);
});

test('normalizeConfirmOptions handles string shorthand, nullish input, variants, trimming, and overrides', () => {
  const fromStr = { ...normalizeConfirmOptions('  Xóa dòng này?  ') };
  assert.deepEqual(fromStr, {
    title: 'Xác nhận thao tác',
    message: 'Xóa dòng này?',
    description: '',
    variant: 'warning',
    confirmText: 'Tiếp tục',
    cancelText: 'Hủy',
  });

  const fromNull = normalizeConfirmOptions(null);
  assert.equal(fromNull.variant, 'warning');
  assert.equal(fromNull.message, '');

  const danger = {
    ...normalizeConfirmOptions({
      variant: 'danger',
      message: '  Xóa SKU "A1"? ',
      description: '  Đang dùng bởi 3 dòng  ',
    }),
  };
  assert.deepEqual(danger, {
    title: 'Xác nhận xóa',
    message: 'Xóa SKU "A1"?',
    description: 'Đang dùng bởi 3 dòng',
    variant: 'danger',
    confirmText: 'Xóa',
    cancelText: 'Hủy',
  });

  const info = {
    ...normalizeConfirmOptions({
      variant: 'info',
      title: '  Tải nhiều file Excel ',
      message: 'Sẽ tải 3 file.',
      confirmText: ' Tiếp tục tải ',
      cancelText: ' Đóng lại ',
    }),
  };
  assert.deepEqual(info, {
    title: 'Tải nhiều file Excel',
    message: 'Sẽ tải 3 file.',
    description: '',
    variant: 'info',
    confirmText: 'Tiếp tục tải',
    cancelText: 'Đóng lại',
  });

  const fallback = normalizeConfirmOptions({ variant: 'unknown', message: 'Test' });
  assert.equal(fallback.variant, 'warning');
  assert.equal(fallback.title, 'Xác nhận thao tác');
});

test('createConfirmQueue resolves single confirm true and false cleanly', async () => {
  const q = createConfirmQueue();

  let settled1 = null;
  const p1 = new Promise((resolve) => {
    q.enqueue({ variant: 'danger', message: 'Xóa 1' }, resolve);
  }).then((v) => {
    settled1 = v;
    return v;
  });

  assert.equal(q.getActive().options.message, 'Xóa 1');
  assert.equal(q.getPendingCount(), 0);
  const res1 = q.resolveCurrent(true);
  assert.equal(res1.resolved, true);
  assert.equal(res1.next, null);
  assert.equal(await p1, true);
  assert.equal(settled1, true);

  const p2 = new Promise((resolve) => {
    q.enqueue({ variant: 'warning', message: 'Hủy 2' }, resolve);
  });
  q.resolveCurrent(false);
  assert.equal(await p2, false);
});

test('createConfirmQueue queues multiple concurrent confirms in FIFO order without overwriting', async () => {
  const q = createConfirmQueue();
  const order = [];

  const p1 = new Promise((resolve) => {
    q.enqueue({ message: 'First', variant: 'info' }, resolve);
  }).then((v) => order.push(['First', v]));

  const p2 = new Promise((resolve) => {
    q.enqueue({ message: 'Second', variant: 'danger' }, resolve);
  }).then((v) => order.push(['Second', v]));

  const p3 = new Promise((resolve) => {
    q.enqueue({ message: 'Third', variant: 'warning' }, resolve);
  }).then((v) => order.push(['Third', v]));

  // Active item must stay First while others wait in queue
  assert.equal(q.getActive().options.message, 'First');
  assert.equal(q.getPendingCount(), 2);

  const r1 = q.resolveCurrent(true);
  assert.equal(r1.next.options.message, 'Second');
  assert.equal(q.getPendingCount(), 1);

  const r2 = q.resolveCurrent(false);
  assert.equal(r2.next.options.message, 'Third');
  assert.equal(q.getPendingCount(), 0);

  const r3 = q.resolveCurrent(true);
  assert.equal(r3.next, null);

  await Promise.all([p1, p2, p3]);
  assert.deepEqual(order, [
    ['First', true],
    ['Second', false],
    ['Third', true],
  ]);
});

test('createConfirmQueue safely handles empty resolve, double-resolve, and clearAll', async () => {
  const q = createConfirmQueue();

  // Resolving when idle does nothing
  assert.deepEqual({ ...q.resolveCurrent(true) }, { resolved: false, next: null });

  const results = [];
  const p1 = new Promise((resolve) => {
    q.enqueue({ message: 'Active' }, resolve);
  }).then((v) => results.push(['Active', v]));
  const p2 = new Promise((resolve) => {
    q.enqueue({ message: 'Queued' }, resolve);
  }).then((v) => results.push(['Queued', v]));

  // clearAll resolves active + queued promises with fallback (false)
  q.clearAll(false);
  await Promise.all([p1, p2]);
  assert.deepEqual(results, [
    ['Active', false],
    ['Queued', false],
  ]);
  assert.equal(q.getActive(), null);
  assert.equal(q.getPendingCount(), 0);

  // Calling resolveCurrent again after clearAll is a safe no-op
  assert.equal(q.resolveCurrent(true).resolved, false);
});

test('ConfirmDialog implements accessibility, Escape close, backdrop close, danger cancel focus, and exit animation', () => {
  assert.match(dialogSrc, /role="alertdialog"/);
  assert.match(dialogSrc, /aria-modal="true"/);
  assert.match(dialogSrc, /aria-labelledby="cf-dialog-title"/);
  assert.match(dialogSrc, /aria-describedby="cf-dialog-desc"/);
  assert.match(dialogSrc, /e\.key === 'Escape'/);
  assert.match(dialogSrc, /e\.target === e\.currentTarget/);
  assert.match(
    dialogSrc,
    /normalized\.variant === 'danger'\s*\?\s*cancelBtnRef\.current\s*:\s*confirmBtnRef\.current/,
  );
  assert.match(dialogSrc, /const EXIT_ANIMATION_MS = 180;/);
  assert.match(dialogSrc, /disabled=\{closing\}/);
  assert.match(dialogSrc, /createPortal\(content,\s*document\.body\)/);
});

test('confirm-dialog.css defines enter/exit/icon animations, variants, z-index, and reduced-motion support', () => {
  for (const name of [
    'confirmBackdropIn',
    'confirmBackdropOut',
    'confirmCardIn',
    'confirmCardOut',
    'confirmIconPop',
  ]) {
    assert.match(cssSrc, new RegExp(`@keyframes\\s+${name}\\b`));
  }
  assert.match(cssSrc, /z-index:\s*12000;/);
  assert.match(cssSrc, /\.cf-confirm-btn\.is-danger/);
  assert.match(cssSrc, /\.cf-confirm-btn\.is-warning/);
  assert.match(cssSrc, /\.cf-confirm-btn\.is-info/);
  assert.match(cssSrc, /@media\s*\(prefers-reduced-motion:\s*reduce\)/);
});

test('main.jsx imports confirm-dialog.css and wraps App in ConfirmProvider', () => {
  assert.match(mainSrc, /import\s+['"]\.\/styles\/confirm-dialog\.css['"]/);
  assert.match(
    mainSrc,
    /import\s*\{\s*ConfirmProvider\s*\}\s*from\s*['"]\.\/components\/common\/ConfirmDialog\.jsx['"]/,
  );
  assert.match(mainSrc, /<ConfirmProvider>\s*<App\s*\/>\s*<\/ConfirmProvider>/);
});

test('TemplateModal & SettingsPage replace native confirms with useConfirm (replace JSON warning & delete family danger)', () => {
  const settingsPageSrc = fs.readFileSync(
    path.join(srcDir, 'pages/SettingsPage.jsx'),
    'utf8',
  );
  assert.match(templateModalSrc, /import\s*\{\s*useConfirm\s*\}\s*from\s*'\.\.\/common\/ConfirmDialog'/);
  assert.match(templateModalSrc, /import\s*\{\s*Modal\s*\}\s*from\s*'\.\.\/common\/Modal'/);
  assert.match(templateModalSrc, /const confirm = useConfirm\(\);/);
  assert.match(
    settingsPageSrc,
    /title:\s*'Thay thế toàn bộ mẫu biên bản\?'[\s\S]*?variant:\s*'warning'[\s\S]*?confirmText:\s*'Thay thế'/,
  );
  assert.match(
    templateModalSrc,
    /title:\s*'Xóa mẫu biên bản'[\s\S]*?variant:\s*'danger'[\s\S]*?confirmText:\s*'Xóa mẫu'/,
  );
  assert.doesNotMatch(templateModalSrc, /window\.confirm/);
});

test('DeliveryPage replaces multi-file Excel export confirm with useConfirm (info variant)', () => {
  assert.match(
    deliveryPageSrc,
    /import\s*\{\s*useConfirm\s*\}\s*from\s*'\.\.\/components\/common\/ConfirmDialog'/,
  );
  assert.match(deliveryPageSrc, /const confirm = useConfirm\(\);/);
  assert.match(
    deliveryPageSrc,
    /title:\s*'Tải nhiều file Excel'[\s\S]*?variant:\s*'info'[\s\S]*?confirmText:\s*'Tiếp tục tải'/,
  );
  assert.doesNotMatch(deliveryPageSrc, /window\.confirm/);
});

test('OrderPackingPage replaces delete A1 SKU (with usedCount description) and disconnect DB confirms with useConfirm', () => {
  assert.match(
    orderPackingSrc,
    /import\s*\{\s*useConfirm\s*\}\s*from\s*'\.\.\/components\/common\/ConfirmDialog'/,
  );
  assert.match(orderPackingSrc, /const confirm = useConfirm\(\);/);
  assert.match(
    orderPackingSrc,
    /title:\s*'Xóa SKU khỏi Master A1'[\s\S]*?usedCount > 0[\s\S]*?variant:\s*'danger'[\s\S]*?confirmText:\s*'Xóa SKU'/,
  );
  assert.match(
    orderPackingSrc,
    /title:\s*'Ngắt kết nối Google Sheets Live DB\?'[\s\S]*?variant:\s*'warning'[\s\S]*?confirmText:\s*'Ngắt kết nối'/,
  );
  assert.doesNotMatch(orderPackingSrc, /window\.confirm/);
});
