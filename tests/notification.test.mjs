import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import {
  DEFAULT_NOTIFICATION_DURATION_MS,
  DEFAULT_NOTIFICATION_PLACEMENT,
  MAX_VISIBLE_NOTIFICATIONS,
  NOTIFICATION_DEFAULT_TITLES,
  NOTIFICATION_PLACEMENTS,
  NOTIFICATION_TYPES,
  createNotificationStore,
  groupNotificationsByPlacement,
  inferNotificationType,
  normalizeNotificationOptions,
} from '../src/utils/notificationHelpers.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const srcDir = path.join(rootDir, 'src');

const notifSrc = fs.readFileSync(
  path.join(srcDir, 'components/common/Notification.jsx'),
  'utf8',
);
const cssSrc = fs.readFileSync(
  path.join(srcDir, 'styles/notification.css'),
  'utf8',
);
const mainSrc = fs.readFileSync(path.join(srcDir, 'main.jsx'), 'utf8');
const appSrc = fs.readFileSync(path.join(srcDir, 'App.jsx'), 'utf8');
const globalCssSrc = fs.readFileSync(path.join(srcDir, 'styles/global.css'), 'utf8');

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

test('Notification constants match Ant Design options with topRight default and 4.5s duration', () => {
  assert.deepEqual(NOTIFICATION_PLACEMENTS, [
    'topLeft',
    'topRight',
    'bottomLeft',
    'bottomRight',
  ]);
  assert.equal(DEFAULT_NOTIFICATION_PLACEMENT, 'topRight');
  assert.deepEqual(NOTIFICATION_TYPES, ['success', 'info', 'warning', 'error']);
  assert.equal(DEFAULT_NOTIFICATION_DURATION_MS, 4500);
  assert.equal(MAX_VISIBLE_NOTIFICATIONS, 5);
  assert.deepEqual(Object.keys(NOTIFICATION_DEFAULT_TITLES).sort(), [
    'error',
    'info',
    'success',
    'warning',
  ]);
});

test('inferNotificationType classifies real messages from all app screens accurately', () => {
  // Error cases (including strings containing "đã" like "đã bị hủy" / "đã bị xóa")
  assert.equal(
    inferNotificationType('Lỗi lưu Master A1: Quá thời gian chờ (60 giây). Yêu cầu đã bị hủy.'),
    'error',
  );
  assert.equal(
    inferNotificationType('Không tìm thấy dòng tương ứng trên Google Sheets (có thể đã bị xóa).'),
    'error',
  );
  assert.equal(
    inferNotificationType('Phiên đăng nhập đã hết hạn (10 phút). Vui lòng đăng nhập lại.'),
    'error',
  );
  assert.equal(
    inferNotificationType('Sai tên đăng nhập hoặc mật khẩu.'),
    'error',
  );
  assert.equal(
    inferNotificationType('HTTP 500: Gửi dữ liệu thất bại.'),
    'error',
  );
  assert.equal(
    inferNotificationType('Tài khoản của bạn không có quyền Admin để chỉnh sửa dữ liệu.'),
    'error',
  );

  // Warning cases
  assert.equal(inferNotificationType('Chưa có biên bản để in.'), 'warning');
  assert.equal(inferNotificationType('Hãy lưu thông tin chuyến trước khi xuất.'), 'warning');
  assert.equal(inferNotificationType('Vui lòng nhập mã SKU.'), 'warning');
  assert.equal(inferNotificationType('Chỉ tài khoản Admin mới được phép chỉnh sửa.'), 'warning');
  assert.equal(inferNotificationType('Mã SKU "ABC" đã tồn tại trong Master A1.'), 'warning');
  assert.equal(inferNotificationType('Cảnh báo: SKU đang được sử dụng.'), 'warning');

  // Success cases
  assert.equal(inferNotificationType('Đã thêm SKU "GA12131-GBA" vào dòng 141 trên Google Sheets!'), 'success');
  assert.equal(inferNotificationType('Đã cập nhật dòng Plan ship thành công.'), 'success');
  assert.equal(inferNotificationType('Đã xuất 2 file Excel.'), 'success');
  assert.equal(inferNotificationType('Kết nối thành công tới Google Sheets.'), 'success');
  assert.equal(inferNotificationType('Đã đăng nhập tài khoản Admin.'), 'success');
  assert.equal(
    inferNotificationType('Đăng nhập thành công: V1584553 (Admin) · Hết hạn sau 10 phút.'),
    'success',
  );

  // Partial-success / validation warnings must not be misclassified as error/success
  assert.equal(
    inferNotificationType('Đã lưu mapping, nhưng đọc lại file DC lỗi: timeout'),
    'warning',
  );
  assert.equal(
    inferNotificationType('Đã lưu cục bộ (chờ đồng bộ): mất mạng'),
    'warning',
  );
  assert.equal(
    inferNotificationType('Đã rollback cục bộ; chờ đồng bộ lên Sheets (lỗi mạng).'),
    'warning',
  );
  assert.equal(
    inferNotificationType('Đang đọc file Shipment. Hãy lưu cấu hình sau khi hoàn tất.'),
    'warning',
  );
  assert.equal(
    inferNotificationType('Mật khẩu mới cần ít nhất 6 ký tự.'),
    'warning',
  );
  assert.equal(
    inferNotificationType('Xác nhận mật khẩu mới chưa khớp.'),
    'warning',
  );
  assert.equal(
    inferNotificationType('Cần giữ lại ít nhất 1 mẫu biên bản.'),
    'warning',
  );

  // Info fallback
  assert.equal(inferNotificationType('Đang đồng bộ lại dữ liệu nền...'), 'info');
  assert.equal(inferNotificationType(''), 'info');
});

test('normalizeNotificationOptions handles defaults, explicit types, placements, duration, and progress bar', () => {
  const fromStr = normalizeNotificationOptions('Đã lưu thành công!');
  assert.equal(fromStr.type, 'success');
  assert.equal(fromStr.title, 'Thành công');
  assert.equal(fromStr.description, 'Đã lưu thành công!');
  assert.equal(fromStr.placement, 'topRight');
  assert.equal(fromStr.duration, 4500);
  assert.equal(fromStr.showProgress, true);
  assert.equal(fromStr.pauseOnHover, true);

  // Explicit type overrides inferred type
  const explicit = normalizeNotificationOptions(
    {
      title: '  Lưu ý riêng  ',
      message: '  Đã hoàn tất kiểm tra  ',
      placement: 'bottomLeft',
      duration: 8000,
    },
    'warning',
  );
  assert.equal(explicit.type, 'warning');
  assert.equal(explicit.title, 'Lưu ý riêng');
  assert.equal(explicit.description, 'Đã hoàn tất kiểm tra');
  assert.equal(explicit.placement, 'bottomLeft');
  assert.equal(explicit.duration, 8000);
  assert.equal(explicit.showProgress, true);

  // Invalid placement falls back to topRight; invalid type falls back to inference
  const fallback = normalizeNotificationOptions({
    type: 'mystery',
    placement: 'center',
    description: 'Chưa nhập URL',
    duration: -100,
  });
  assert.equal(fallback.type, 'warning');
  assert.equal(fallback.placement, 'topRight');
  assert.equal(fallback.duration, 4500);
  assert.equal(fallback.showProgress, true);

  // Sticky notification (duration: 0 or null) disables progress bar automatically
  const sticky = normalizeNotificationOptions({
    type: 'error',
    description: 'Lỗi nghiêm trọng',
    duration: 0,
  });
  assert.equal(sticky.duration, 0);
  assert.equal(sticky.showProgress, false);

  // showProgress: false hides bar even when auto-closing
  const noBar = normalizeNotificationOptions({
    type: 'info',
    description: 'Không có thanh tiến trình',
    duration: 3000,
    showProgress: false,
    pauseOnHover: false,
  });
  assert.equal(noBar.showProgress, false);
  assert.equal(noBar.pauseOnHover, false);
});

test('groupNotificationsByPlacement groups items into all 4 corners accurately', () => {
  const grouped = groupNotificationsByPlacement([
    { id: '1', placement: 'topLeft' },
    { id: '2', placement: 'topRight' },
    { id: '3', placement: 'bottomLeft' },
    { id: '4', placement: 'bottomRight' },
    { id: '5', placement: 'topRight' },
  ]);
  assert.deepEqual(grouped.topLeft.map((i) => i.id), ['1']);
  assert.deepEqual(grouped.topRight.map((i) => i.id), ['2', '5']);
  assert.deepEqual(grouped.bottomLeft.map((i) => i.id), ['3']);
  assert.deepEqual(grouped.bottomRight.map((i) => i.id), ['4']);
});

test('createNotificationStore handles open, key updates, per-placement maxCount, closing, remove, and clear', () => {
  const store = createNotificationStore({ maxCount: 2 });

  const a = store.open({ key: 'sync', description: 'Đang đồng bộ...' }, 'info');
  assert.equal(a.updated, false);
  assert.equal(store.getItems().length, 1);

  // Re-opening same key updates in place and bumps revision
  const a2 = store.open({ key: 'sync', description: 'Đã đồng bộ xong!' }, 'success');
  assert.equal(a2.updated, true);
  assert.equal(a2.id, a.id);
  assert.equal(store.getItems().length, 1);
  assert.equal(store.getItems()[0].type, 'success');
  assert.equal(store.getItems()[0].revision, 1);

  // Fill topRight beyond maxCount=2 while keeping a notification in bottomLeft
  store.open({ description: 'BL-1', placement: 'bottomLeft' }, 'info');
  const b = store.open({ description: 'TR-2', placement: 'topRight' }, 'warning');
  const c = store.open({ description: 'TR-3', placement: 'topRight' }, 'error');

  const topRightIds = store
    .getItems()
    .filter((i) => i.placement === 'topRight')
    .map((i) => i.id);
  assert.deepEqual(topRightIds, [b.id, c.id]); // oldest topRight dropped, bottomLeft untouched
  assert.equal(
    store.getItems().filter((i) => i.placement === 'bottomLeft').length,
    1,
  );

  // markClosing marks once
  assert.equal(store.markClosing(b.id).changed, true);
  assert.equal(store.markClosing(b.id).changed, false);
  assert.equal(store.remove(b.id).removed, true);
  assert.equal(store.remove(b.id).removed, false);

  // Clear only bottomLeft keeps topRight
  store.clear('bottomLeft');
  assert.equal(
    store.getItems().filter((i) => i.placement === 'bottomLeft').length,
    0,
  );
  assert.equal(
    store.getItems().filter((i) => i.placement === 'topRight').length,
    1,
  );

  // Clear all
  store.clear();
  assert.equal(store.getItems().length, 0);
});

test('Notification.jsx and notification.css implement Ant Design API, animations, progress bar, and hover pause', () => {
  for (const token of [
    'export function NotificationItem',
    'export function NotificationContainer',
    'export function NotificationProvider',
    'export function useNotification',
    "success: (opts) => openWithDefaults(opts, 'success')",
    "info: (opts) => openWithDefaults(opts, 'info')",
    "warning: (opts) => openWithDefaults(opts, 'warning')",
    "error: (opts) => openWithDefaults(opts, 'error')",
    'showToast',
    'ntf-progress-bar',
    'animationDuration:',
    'onMouseEnter',
    'onMouseLeave',
    'onClick={handleCardClick}',
    'e.stopPropagation();',
    'createPortal(content, document.body)',
  ]) {
    assert.ok(notifSrc.includes(token), `Missing "${token}" in Notification.jsx`);
  }

  for (const cssToken of [
    '.ntf-container.is-topRight',
    '.ntf-container.is-topLeft',
    '.ntf-container.is-bottomRight',
    '.ntf-container.is-bottomLeft',
    'cursor: pointer;',
    '.ntf-card.is-closing',
    'pointer-events: none;',
    '@keyframes ntfSlideInRight',
    '@keyframes ntfSlideOutRight',
    '@keyframes ntfSlideInLeft',
    '@keyframes ntfSlideOutLeft',
    '@keyframes ntfProgress',
    '.ntf-card.is-paused .ntf-progress-bar',
    '.ntf-progress-bar.is-success',
    '.ntf-progress-bar.is-info',
    '.ntf-progress-bar.is-warning',
    '.ntf-progress-bar.is-error',
    '@media (prefers-reduced-motion: reduce)',
  ]) {
    assert.ok(cssSrc.includes(cssToken), `Missing "${cssToken}" in notification.css`);
  }
});

test('Old Toast is completely replaced across main.jsx, App.jsx, global.css, and all screens/hooks', () => {
  assert.equal(fs.existsSync(path.join(srcDir, 'components/common/Toast.jsx')), false);
  assert.equal(fs.existsSync(path.join(srcDir, 'hooks/useToast.js')), false);
  assert.doesNotMatch(globalCssSrc, /(?:^|\r?\n)\.toast\s*\{/);

  for (const file of listSourceFiles(srcDir)) {
    const rel = path.relative(rootDir, file).replace(/\\/g, '/');
    const content = fs.readFileSync(file, 'utf8');
    assert.doesNotMatch(content, /components\/common\/Toast/, rel);
    assert.doesNotMatch(content, /hooks\/useToast/, rel);
  }

  assert.match(mainSrc, /import\s+['"]\.\/styles\/notification\.css['"]/);
  assert.match(
    mainSrc,
    /<NotificationProvider\s+defaultPlacement="topRight">[\s\S]*<App\s*\/>[\s\S]*<\/NotificationProvider>/,
  );

  // Verify every screen/hook wired in App.jsx receives notification.showToast
  assert.match(appSrc, /useNotification\(\)/);
  assert.match(appSrc, /useAuth\(notification\.showToast\)/);
  assert.match(appSrc, /useTemplateManager\(notification\.showToast(?:,\s*auth)?\)/);
  assert.match(appSrc, /useDeliveryStore\(notification\.showToast,\s*templateManager\)/);
  assert.match(appSrc, /useOrderPackingStore\(notification\.showToast,\s*auth\)/);
  assert.match(appSrc, /<OrderPackingPage[\s\S]*?showToast=\{notification\.showToast\}/);
  assert.match(appSrc, /<DeliveryPage[\s\S]*?showToast=\{notification\.showToast\}/);
  assert.match(appSrc, /<SignatureModal[\s\S]*?onError=\{notification\.showToast\}/);
  assert.match(appSrc, /<LoginModal[\s\S]*?showToast=\{notification\.showToast\}/);
  assert.doesNotMatch(appSrc, /<Toast\b/);
});
