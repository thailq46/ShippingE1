export const NOTIFICATION_PLACEMENTS = [
  'topLeft',
  'topRight',
  'bottomLeft',
  'bottomRight',
];

export const DEFAULT_NOTIFICATION_PLACEMENT = 'topRight';

export const NOTIFICATION_TYPES = ['success', 'info', 'warning', 'error'];

export const DEFAULT_NOTIFICATION_DURATION_MS = 4500;

export const MAX_VISIBLE_NOTIFICATIONS = 5;

export const NOTIFICATION_DEFAULT_TITLES = {
  success: 'Thành công',
  info: 'Thông báo',
  warning: 'Cảnh báo',
  error: 'Lỗi',
};

/**
 * Tự suy luận loại thông báo (error / warning / success / info) khi truyền vào chuỗi thuần
 * để tương thích với toàn bộ các lệnh showToast('...') hiện có trong ứng dụng.
 */
export function inferNotificationType(text) {
  const raw = String(text || '').trim();
  if (!raw) return 'info';
  const lower = raw.toLowerCase();

  // 1. Ưu tiên kiểm tra cảnh báo "lưu cục bộ / một phần thành công" trước
  //    (vd: "Đã lưu mapping, nhưng đọc lại file DC lỗi", "Đã lưu cục bộ (chờ đồng bộ)", "chưa lưu được")
  if (
    /chờ đồng bộ|nhưng\s.*(?:lỗi|chưa)|chưa\s+(?:lưu|xóa|đồng bộ)\s+được/.test(
      lower,
    )
  ) {
    return 'warning';
  }

  // 2. Kiểm tra lỗi thực sự — tránh bắt nhầm cụm "hết hạn sau ..." (chỉ thông báo thời hạn token)
  const lowerWithoutExpiryNote = lower.replace(/hết hạn sau\s+\d+\s*\S*/g, '');
  if (
    /^lỗi\b|^http\s+\d{3}|thất bại|không thể|không tìm thấy|không hợp lệ|không khớp|không kết nối được|không gửi được|không đọc được|không có quyền|không được phép|không mở được|quá thời gian chờ|đã hết hạn|hết hạn|đã bị hủy|đã bị vô hiệu hóa|sai api key|sai tên đăng nhập|mật khẩu hiện tại không chính xác|từ chối|bị chặn|\berror\b|\bfailed?\b/.test(
      lowerWithoutExpiryNote,
    )
  ) {
    return 'error';
  }

  // 3. Kiểm tra cảnh báo / nhắc người dùng thao tác
  if (
    /^cảnh báo|^chưa\s|^hãy\s|^vui lòng|^bạn cần|^cần\s+giữ|^đang đọc\b|chỉ tài khoản admin|đang bận|đã tồn tại|trùng\s|thiếu\s|vượt ngưỡng|vượt quá|phải\s+ít nhất|cần\s+ít nhất|chưa khớp|phải là\s|tối đa|không được để trống/.test(
      lower,
    )
  ) {
    return 'warning';
  }

  // 4. Kiểm tra thành công (tránh bắt nhầm cụm "sau khi hoàn tất")
  const lowerWithoutAfterDone = lower.replace(/sau khi hoàn tất/g, '');
  if (
    /^đã\s|thành công|hoàn tất|đã lưu|đã thêm|đã cập nhật|đã xóa|đã xuất|đã tải|đã đồng bộ|đã kết nối|đã đổi|đã đăng nhập|đã tạo|đã khôi phục|đã áp dụng|đã đặt lại|kết nối thành công/.test(
      lowerWithoutAfterDone,
    )
  ) {
    return 'success';
  }

  return 'info';
}

export function normalizeNotificationOptions(input, explicitType = null) {
  const opts =
    typeof input === 'string' || typeof input === 'number'
      ? { description: String(input) }
      : input && typeof input === 'object'
        ? input
        : {};

  const description = String(
    opts.description !== undefined ? opts.description : opts.message || '',
  ).trim();

  const rawType = explicitType || opts.type;
  const type = NOTIFICATION_TYPES.includes(rawType)
    ? rawType
    : inferNotificationType(
        `${opts.title ? `${opts.title} ` : ''}${description}`,
      );

  const placement = NOTIFICATION_PLACEMENTS.includes(opts.placement)
    ? opts.placement
    : DEFAULT_NOTIFICATION_PLACEMENT;

  let duration = DEFAULT_NOTIFICATION_DURATION_MS;
  if (opts.duration === 0 || opts.duration === null) {
    duration = 0;
  } else if (
    typeof opts.duration === 'number' &&
    Number.isFinite(opts.duration) &&
    opts.duration > 0
  ) {
    duration = Math.round(opts.duration);
  }

  const title = String(
    opts.title !== undefined && String(opts.title).trim() !== ''
      ? opts.title
      : NOTIFICATION_DEFAULT_TITLES[type],
  ).trim();

  const showProgress =
    opts.showProgress !== undefined ? Boolean(opts.showProgress) : duration > 0;

  return {
    key: opts.key !== undefined && opts.key !== null ? String(opts.key) : null,
    type,
    title,
    description,
    placement,
    duration,
    showProgress: showProgress && duration > 0,
    pauseOnHover: opts.pauseOnHover !== false,
  };
}

export function groupNotificationsByPlacement(items = []) {
  const grouped = {
    topLeft: [],
    topRight: [],
    bottomLeft: [],
    bottomRight: [],
  };
  for (const item of items) {
    const key = NOTIFICATION_PLACEMENTS.includes(item.placement)
      ? item.placement
      : DEFAULT_NOTIFICATION_PLACEMENT;
    grouped[key].push(item);
  }
  return grouped;
}

/**
 * Store thuần cho danh sách thông báo (hỗ trợ cập nhật theo `key`, giới hạn `maxCount` mỗi góc,
 * đóng có animation, và xóa theo góc hoặc tất cả).
 */
export function createNotificationStore({
  maxCount = MAX_VISIBLE_NOTIFICATIONS,
} = {}) {
  let items = [];
  let seq = 1;

  const getItems = () => items.slice();

  const open = (input, explicitType = null) => {
    const normalized = normalizeNotificationOptions(input, explicitType);
    let id;

    if (normalized.key) {
      const existing = items.find((it) => it.key === normalized.key);
      if (existing) {
        id = existing.id;
        items = items.map((it) =>
          it.id === id
            ? {
                ...normalized,
                id,
                closing: false,
                createdAt: Date.now(),
                revision: (it.revision || 0) + 1,
              }
            : it,
        );
        return { id, items: getItems(), updated: true };
      }
    }

    id = `notif_${seq++}`;
    const nextItem = {
      ...normalized,
      id,
      closing: false,
      createdAt: Date.now(),
      revision: 0,
    };

    const next = [...items, nextItem];
    // Giới hạn tối đa maxCount thông báo chưa đóng ở cùng một placement
    const samePlacementActive = next.filter(
      (it) => it.placement === normalized.placement && !it.closing,
    );
    if (samePlacementActive.length > maxCount) {
      const overflowCount = samePlacementActive.length - maxCount;
      const toDrop = new Set(
        samePlacementActive.slice(0, overflowCount).map((it) => it.id),
      );
      items = next.filter((it) => !toDrop.has(it.id));
    } else {
      items = next;
    }

    return { id, items: getItems(), updated: false };
  };

  const markClosing = (id) => {
    let changed = false;
    items = items.map((it) => {
      if (it.id === id && !it.closing) {
        changed = true;
        return { ...it, closing: true };
      }
      return it;
    });
    return { changed, items: getItems() };
  };

  const remove = (id) => {
    const before = items.length;
    items = items.filter((it) => it.id !== id);
    return { removed: items.length !== before, items: getItems() };
  };

  const clear = (placement = null) => {
    if (placement && NOTIFICATION_PLACEMENTS.includes(placement)) {
      items = items.filter((it) => it.placement !== placement);
    } else {
      items = [];
    }
    return getItems();
  };

  return {
    getItems,
    open,
    markClosing,
    remove,
    clear,
  };
}
