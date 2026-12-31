import { AlertTriangle, Info, Trash2, X } from 'lucide-react';
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useRef,
  useState,
} from 'react';
import { createPortal } from 'react-dom';

const ConfirmContext = createContext(null);

const VARIANT_META = {
  danger: {
    Icon: Trash2,
    defaultTitle: 'Xác nhận xóa',
    defaultConfirmText: 'Xóa',
    defaultCancelText: 'Hủy',
  },
  warning: {
    Icon: AlertTriangle,
    defaultTitle: 'Xác nhận thao tác',
    defaultConfirmText: 'Tiếp tục',
    defaultCancelText: 'Hủy',
  },
  info: {
    Icon: Info,
    defaultTitle: 'Xác nhận',
    defaultConfirmText: 'Đồng ý',
    defaultCancelText: 'Đóng',
  },
};

export function normalizeConfirmOptions(input) {
  const opts = typeof input === 'string' ? { message: input } : input || {};
  const variant = VARIANT_META[opts.variant] ? opts.variant : 'warning';
  const meta = VARIANT_META[variant];
  return {
    title: String(opts.title || meta.defaultTitle).trim(),
    message: String(opts.message || '').trim(),
    description: String(opts.description || '').trim(),
    variant,
    confirmText: String(opts.confirmText || meta.defaultConfirmText).trim(),
    cancelText: String(opts.cancelText || meta.defaultCancelText).trim(),
  };
}

/**
 * Hàng đợi Promise thuần cho ConfirmDialog (dễ test unit, không bao giờ ghi đè hoặc treo Promise khi mở nối tiếp).
 */
export function createConfirmQueue() {
  let queue = [];
  let active = null;
  let seq = 1;

  return {
    enqueue(options, resolve) {
      const item = {
        id: seq++,
        options: normalizeConfirmOptions(options),
        resolve,
        settled: false,
      };
      if (!active) {
        active = item;
      } else {
        queue.push(item);
      }
      return active;
    },
    resolveCurrent(result) {
      if (!active || active.settled) {
        return { resolved: false, next: active };
      }
      const done = active;
      done.settled = true;
      active = queue.length > 0 ? queue.shift() : null;
      if (typeof done.resolve === 'function') {
        done.resolve(Boolean(result));
      }
      return { resolved: true, done, next: active };
    },
    getActive() {
      return active;
    },
    getPendingCount() {
      return queue.length;
    },
    clearAll(fallbackResult = false) {
      const toSettle = [...(active ? [active] : []), ...queue];
      active = null;
      queue = [];
      for (const item of toSettle) {
        if (!item.settled) {
          item.settled = true;
          if (typeof item.resolve === 'function') {
            item.resolve(Boolean(fallbackResult));
          }
        }
      }
    },
  };
}

const EXIT_ANIMATION_MS = 180;

export function ConfirmDialog({
  open,
  closing = false,
  options,
  onConfirm,
  onCancel,
}) {
  const cancelBtnRef = useRef(null);
  const confirmBtnRef = useRef(null);
  const normalized = normalizeConfirmOptions(options);
  const { Icon } = VARIANT_META[normalized.variant];

  useEffect(() => {
    if (!open) return undefined;
    // Với thao tác nguy hiểm (danger), ưu tiên focus nút Hủy để tránh lỡ bấm Enter xóa nhầm!
    const target =
      normalized.variant === 'danger'
        ? cancelBtnRef.current
        : confirmBtnRef.current;
    const focusTimer = window.setTimeout(() => {
      target?.focus();
    }, 20);

    const onKeyDown = (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onCancel?.();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.clearTimeout(focusTimer);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [open, normalized.variant, onCancel]);

  if (!open) return null;

  const content = (
    <div
      className={`cf-backdrop${closing ? ' is-closing' : ''}`}
      role="presentation"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) {
          onCancel?.();
        }
      }}
    >
      <div
        className={`cf-card is-${normalized.variant}${closing ? ' is-closing' : ''}`}
        role="alertdialog"
        aria-modal="true"
        aria-labelledby="cf-dialog-title"
        aria-describedby="cf-dialog-desc"
      >
        <button
          type="button"
          className="cf-close-btn"
          aria-label="Đóng hộp thoại"
          disabled={closing}
          onClick={onCancel}
        >
          <X size={16} />
        </button>

        <div className="cf-body">
          <div className={`cf-icon-ring is-${normalized.variant}`} aria-hidden="true">
            <Icon size={22} />
          </div>
          <div className="cf-text-col">
            <h3 id="cf-dialog-title" className="cf-title">
              {normalized.title}
            </h3>
            <p id="cf-dialog-desc" className="cf-message">
              {normalized.message}
            </p>
            {normalized.description && (
              <div className={`cf-description is-${normalized.variant}`}>
                {normalized.description}
              </div>
            )}
          </div>
        </div>

        <div className="cf-footer">
          <button
            ref={cancelBtnRef}
            type="button"
            className="btn cf-cancel-btn"
            disabled={closing}
            onClick={onCancel}
          >
            {normalized.cancelText}
          </button>
          <button
            ref={confirmBtnRef}
            type="button"
            className={`btn cf-confirm-btn is-${normalized.variant}`}
            disabled={closing}
            onClick={onConfirm}
          >
            {normalized.confirmText}
          </button>
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined'
    ? createPortal(content, document.body)
    : content;
}

export function ConfirmProvider({ children }) {
  const queueRef = useRef(null);
  if (!queueRef.current) {
    queueRef.current = createConfirmQueue();
  }
  const closingTimerRef = useRef(null);
  const isClosingRef = useRef(false);

  const [activeItem, setActiveItem] = useState(null);
  const [closing, setClosing] = useState(false);

  useEffect(() => {
    const queue = queueRef.current;
    return () => {
      if (closingTimerRef.current) {
        window.clearTimeout(closingTimerRef.current);
      }
      queue.clearAll(false);
    };
  }, []);

  const confirm = useCallback(
    (options) =>
      new Promise((resolve) => {
        const nextActive = queueRef.current.enqueue(options, resolve);
        if (!isClosingRef.current) {
          setActiveItem(nextActive);
          setClosing(false);
        }
      }),
    [],
  );

  const settle = useCallback((result) => {
    if (isClosingRef.current || !queueRef.current.getActive()) return;
    isClosingRef.current = true;
    setClosing(true);

    closingTimerRef.current = window.setTimeout(() => {
      closingTimerRef.current = null;
      const { next } = queueRef.current.resolveCurrent(result);
      isClosingRef.current = false;
      setClosing(false);
      setActiveItem(next);
    }, EXIT_ANIMATION_MS);
  }, []);

  return (
    <ConfirmContext.Provider value={confirm}>
      {children}
      <ConfirmDialog
        open={Boolean(activeItem)}
        closing={closing}
        options={activeItem?.options}
        onConfirm={() => settle(true)}
        onCancel={() => settle(false)}
      />
    </ConfirmContext.Provider>
  );
}

export function useConfirm() {
  const ctx = useContext(ConfirmContext);
  if (!ctx) {
    throw new Error('useConfirm must be used inside <ConfirmProvider>.');
  }
  return ctx;
}
