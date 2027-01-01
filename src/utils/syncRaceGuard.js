/**
 * Bộ điều phối chống race condition khi chuyển đổi nhanh giữa các Model (VD: PKK4 -> CGY4 -> 4CS4).
 * Đảm bảo:
 *  - Request cũ luôn bị abort ngay khi chuyển sang Model mới
 *  - Response về trễ (out-of-order) từ Model cũ bị bỏ qua 100% (không chớp đè dữ liệu)
 *  - `finally` của request cũ bị hủy không bao giờ tắt cờ `isSyncing` của request mới
 */
export function createSyncController() {
  let seq = 0;
  let currentModelKey = '';
  let activeAbortController = null;

  const abortActiveOnly = () => {
    if (activeAbortController) {
      try {
        activeAbortController.abort();
      } catch {
        // ignore abort errors
      }
      activeAbortController = null;
    }
  };

  return {
    start(modelKey = '') {
      abortActiveOnly();
      seq += 1;
      currentModelKey = String(modelKey || '');
      const controller =
        typeof AbortController !== 'undefined' ? new AbortController() : null;
      activeAbortController = controller;
      return {
        seq,
        modelKey: currentModelKey,
        signal: controller ? controller.signal : undefined,
      };
    },
    isLatest(tokenSeq, tokenModelKey = '') {
      if (tokenSeq !== seq) return false;
      if (currentModelKey && String(tokenModelKey || '') !== currentModelKey) {
        return false;
      }
      return true;
    },
    cancelActive(nextModelKey) {
      abortActiveOnly();
      seq += 1;
      if (nextModelKey !== undefined) {
        currentModelKey = String(nextModelKey || '');
      }
      return { seq, modelKey: currentModelKey };
    },
    finish(tokenSeq) {
      if (tokenSeq !== seq) return false;
      activeAbortController = null;
      return true;
    },
    getState() {
      return {
        seq,
        currentModelKey,
        hasActiveAbort: Boolean(activeAbortController),
      };
    },
  };
}
