import { AlertTriangle, CheckCircle2, Info, X, XCircle } from 'lucide-react';
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { createPortal } from 'react-dom';
import {
  DEFAULT_NOTIFICATION_DURATION_MS,
  DEFAULT_NOTIFICATION_PLACEMENT,
  MAX_VISIBLE_NOTIFICATIONS,
  NOTIFICATION_PLACEMENTS,
  createNotificationStore,
  groupNotificationsByPlacement,
} from '../../utils/notificationHelpers';

export {
  DEFAULT_NOTIFICATION_DURATION_MS,
  DEFAULT_NOTIFICATION_PLACEMENT,
  MAX_VISIBLE_NOTIFICATIONS,
  NOTIFICATION_PLACEMENTS,
};

const EXIT_ANIMATION_MS = 220;

const TYPE_ICONS = {
  success: CheckCircle2,
  info: Info,
  warning: AlertTriangle,
  error: XCircle,
};

const NotificationContext = createContext(null);

export function NotificationItem({ item, onRequestClose }) {
  const Icon = TYPE_ICONS[item.type] || Info;
  const [paused, setPaused] = useState(false);

  const remainingRef = useRef(item.duration);
  const startedAtRef = useRef(Date.now());
  const timerRef = useRef(null);

  // Reset bộ đếm khi thông báo mới xuất hiện hoặc được cập nhật lại cùng key
  useEffect(() => {
    remainingRef.current = item.duration;
    setPaused(false);
  }, [item.id, item.revision, item.duration]);

  useEffect(() => {
    if (!item.duration || item.duration <= 0 || item.closing || paused) {
      return undefined;
    }

    startedAtRef.current = Date.now();
    timerRef.current = window.setTimeout(() => {
      timerRef.current = null;
      onRequestClose(item.id);
    }, Math.max(0, remainingRef.current));

    return () => {
      if (timerRef.current !== null) {
        window.clearTimeout(timerRef.current);
        timerRef.current = null;
      }
      const elapsed = Date.now() - startedAtRef.current;
      remainingRef.current = Math.max(0, remainingRef.current - elapsed);
    };
  }, [item.id, item.revision, item.duration, item.closing, paused, onRequestClose]);

  const role =
    item.type === 'error' || item.type === 'warning' ? 'alert' : 'status';
  const ariaLive = item.type === 'error' ? 'assertive' : 'polite';

  const handleCardClick = () => {
    if (item.closing) return;
    // Cho phép bôi đen copy nội dung lỗi mà không tự đóng nhầm
    const selectedText =
      typeof window !== 'undefined' ? window.getSelection?.()?.toString() : '';
    if (selectedText && selectedText.length > 0) return;
    onRequestClose(item.id);
  };

  return (
    <div
      className={`ntf-card is-${item.type}${item.closing ? ' is-closing' : ''}${
        paused ? ' is-paused' : ''
      }`}
      role={role}
      aria-live={ariaLive}
      title="Nhấn để đóng thông báo"
      onClick={handleCardClick}
      onMouseEnter={() => {
        if (item.pauseOnHover && item.duration > 0) setPaused(true);
      }}
      onMouseLeave={() => {
        if (item.pauseOnHover && item.duration > 0) setPaused(false);
      }}
    >
      <div className="ntf-body">
        <span className={`ntf-icon is-${item.type}`} aria-hidden="true">
          <Icon size={20} />
        </span>
        <div className="ntf-content">
          <div className="ntf-title">{item.title}</div>
          {item.description && (
            <div className="ntf-description">{item.description}</div>
          )}
        </div>
        <button
          type="button"
          className="ntf-close-btn"
          aria-label="Đóng thông báo"
          onClick={(e) => {
            e.stopPropagation();
            onRequestClose(item.id);
          }}
        >
          <X size={15} />
        </button>
      </div>

      {item.showProgress && item.duration > 0 && (
        <div className="ntf-progress-track" aria-hidden="true">
          <div
            key={`${item.id}_${item.revision}`}
            className={`ntf-progress-bar is-${item.type}`}
            style={{ animationDuration: `${item.duration}ms` }}
          />
        </div>
      )}
    </div>
  );
}

export function NotificationContainer({ items, onRequestClose }) {
  const grouped = useMemo(() => groupNotificationsByPlacement(items), [items]);
  const hasAny = items.length > 0;
  if (!hasAny) return null;

  const content = (
    <>
      {NOTIFICATION_PLACEMENTS.map((placement) => {
        const list = grouped[placement];
        if (!list || list.length === 0) return null;
        return (
          <div
            key={placement}
            className={`ntf-container is-${placement}`}
            data-placement={placement}
          >
            {list.map((item) => (
              <NotificationItem
                key={item.id}
                item={item}
                onRequestClose={onRequestClose}
              />
            ))}
          </div>
        );
      })}
    </>
  );

  return typeof document !== 'undefined'
    ? createPortal(content, document.body)
    : content;
}

export function NotificationProvider({
  children,
  defaultPlacement = DEFAULT_NOTIFICATION_PLACEMENT,
  defaultDuration = DEFAULT_NOTIFICATION_DURATION_MS,
  maxCount = MAX_VISIBLE_NOTIFICATIONS,
}) {
  const storeRef = useRef(null);
  if (!storeRef.current) {
    storeRef.current = createNotificationStore({ maxCount });
  }
  const exitTimersRef = useRef(new Map());
  const [items, setItems] = useState([]);

  useEffect(() => {
    const timers = exitTimersRef.current;
    return () => {
      timers.forEach((timerId) => window.clearTimeout(timerId));
      timers.clear();
    };
  }, []);

  const requestClose = useCallback((id) => {
    const { changed, items: nextItems } = storeRef.current.markClosing(id);
    if (!changed) return;
    setItems(nextItems);

    const existingTimer = exitTimersRef.current.get(id);
    if (existingTimer) window.clearTimeout(existingTimer);

    const timerId = window.setTimeout(() => {
      exitTimersRef.current.delete(id);
      const res = storeRef.current.remove(id);
      setItems(res.items);
    }, EXIT_ANIMATION_MS);
    exitTimersRef.current.set(id, timerId);
  }, []);

  const openWithDefaults = useCallback(
    (input, explicitType = null) => {
      const normalizedInput =
        typeof input === 'string' || typeof input === 'number'
          ? {
              description: String(input),
              placement: defaultPlacement,
              duration: defaultDuration,
            }
          : {
              placement: defaultPlacement,
              duration: defaultDuration,
              ...(input || {}),
            };

      const { id, items: nextItems } = storeRef.current.open(
        normalizedInput,
        explicitType,
      );

      // Nếu cập nhật lại cùng key đang đóng, hủy timer remove cũ
      const oldTimer = exitTimersRef.current.get(id);
      if (oldTimer) {
        window.clearTimeout(oldTimer);
        exitTimersRef.current.delete(id);
      }

      setItems(nextItems);
      return id;
    },
    [defaultPlacement, defaultDuration],
  );

  const destroy = useCallback((placement = null) => {
    const timers = exitTimersRef.current;
    if (!placement) {
      timers.forEach((t) => window.clearTimeout(t));
      timers.clear();
    }
    const nextItems = storeRef.current.clear(placement);
    setItems(nextItems);
  }, []);

  const api = useMemo(() => {
    const showToast = (msg, extraOptions) => {
      if (extraOptions && typeof extraOptions === 'object') {
        return openWithDefaults({
          ...(typeof msg === 'object' && msg !== null ? msg : { description: msg }),
          ...extraOptions,
        });
      }
      return openWithDefaults(msg);
    };

    return {
      open: (opts) => openWithDefaults(opts),
      success: (opts) => openWithDefaults(opts, 'success'),
      info: (opts) => openWithDefaults(opts, 'info'),
      warning: (opts) => openWithDefaults(opts, 'warning'),
      error: (opts) => openWithDefaults(opts, 'error'),
      close: requestClose,
      destroy,
      showToast,
    };
  }, [openWithDefaults, requestClose, destroy]);

  return (
    <NotificationContext.Provider value={api}>
      {children}
      <NotificationContainer items={items} onRequestClose={requestClose} />
    </NotificationContext.Provider>
  );
}

export function useNotification() {
  const ctx = useContext(NotificationContext);
  if (!ctx) {
    throw new Error('useNotification must be used inside <NotificationProvider>.');
  }
  return ctx;
}
