/**
 * DeliveryHub — Frontend Batched Audit & Error Logger Middleware
 * ==============================================================
 * Mirrors apps-script/DriveLogger.gs:
 * - Buffers log entries in memory (ring-capped to avoid memory leaks offline)
 * - Auto-flushes in batches every 15s, at 20 entries, or on page hide/unload
 * - Redacts passwords, API keys, tokens, secrets & base64 payloads before leaving browser
 * - Strictly non-blocking & fail-safe (never throws or breaks UI workflows)
 */

import {APP_ENV_CONFIG} from '../config/appConfig.js';
import {STORAGE_KEYS} from '../constants/storageKeys.js';

export const DEFAULT_FLUSH_INTERVAL_MS = 15000;
export const DEFAULT_MAX_BATCH_SIZE = 20;
export const DEFAULT_MAX_QUEUE_SIZE = 200;
export const MAX_CLIENT_DEPTH = 5;
export const MAX_CLIENT_STRING_LEN = 1200;

const SENSITIVE_KEY_RE =
  /^(password|oldpassword|newpassword|passwordhash|password_hash|apikey|api_key|token|authtoken|auth_token|accesstoken|refreshtoken|jwt|jwtsecret|jwt_secret|authorization|cookie|secret|pin|settingspin|settings_pin|credential|credentials)$/i;

const LEVEL_PRIORITY = {
  DEBUG: 10,
  INFO: 20,
  WARN: 30,
  ERROR: 40,
};

export function sanitizeLogData(value, depth = 0, seen = new WeakSet()) {
  if (value === null || value === undefined) return value;
  const t = typeof value;
  if (t === 'boolean' || t === 'number') {
    return t === 'boolean' || Number.isFinite(value) ? value : String(value);
  }
  if (t === 'string') {
    return value.length > MAX_CLIENT_STRING_LEN
      ? `${value.slice(0, MAX_CLIENT_STRING_LEN)}...[truncated:${value.length}]`
      : value;
  }
  if (t === 'function') return '[Function]';
  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? '[InvalidDate]' : value.toISOString();
  }
  if (value instanceof Error) {
    return {
      name: value.name || 'Error',
      message: sanitizeLogData(String(value.message || ''), depth + 1, seen),
      stack: value.stack
        ? sanitizeLogData(String(value.stack), depth + 1, seen)
        : undefined,
    };
  }
  if (depth >= MAX_CLIENT_DEPTH) return '[MaxDepth]';
  if (seen.has(value)) return '[Circular]';

  seen.add(value);
  try {
    if (Array.isArray(value)) {
      const cap = Math.min(value.length, 50);
      const out = [];
      for (let i = 0; i < cap; i += 1) {
        out.push(sanitizeLogData(value[i], depth + 1, seen));
      }
      if (value.length > cap) {
        out.push(`[+${value.length - cap} more items]`);
      }
      return out;
    }

    const out = {};
    const keys = Object.keys(value);
    const keyCap = Math.min(keys.length, 60);
    for (let i = 0; i < keyCap; i += 1) {
      const k = keys[i];
      if (SENSITIVE_KEY_RE.test(k)) {
        out[k] = '[REDACTED]';
      } else if (/base64/i.test(k) && typeof value[k] === 'string') {
        out[k] = `[BASE64_OMITTED:${value[k].length}_chars]`;
      } else {
        out[k] = sanitizeLogData(value[k], depth + 1, seen);
      }
    }
    if (keys.length > keyCap) {
      out._omittedKeys = keys.length - keyCap;
    }
    return out;
  } finally {
    seen.delete(value);
  }
}

function readStoredActor() {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return undefined;
    const raw = window.localStorage.getItem(STORAGE_KEYS.AUTH_SESSION);
    if (!raw) return undefined;
    const parsed = JSON.parse(raw);
    if (!parsed?.user?.username) return undefined;
    return {
      username: String(parsed.user.username),
      role: String(parsed.user.role || 'user').toLowerCase(),
    };
  } catch {
    return undefined;
  }
}

function readCurrentRoute() {
  try {
    if (typeof window === 'undefined' || !window.location) return undefined;
    return `${window.location.pathname || '/'}${window.location.search || ''}`;
  } catch {
    return undefined;
  }
}

function generateClientTraceId() {
  try {
    if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
      return `cli_${crypto.randomUUID().replace(/-/g, '').slice(0, 12)}`;
    }
  } catch {
    // fallback below
  }
  return `cli_${Math.random().toString(36).slice(2, 14)}`;
}

export function createLogger(options = {}) {
  const endpointUrl = String(options.endpointUrl || '').trim();
  const apiKey = String(options.apiKey || '').trim();
  const service = String(options.service || 'DeliveryHub-Web').trim();
  const minLevel = String(options.minLevel || 'INFO').toUpperCase();
  const minPriority = LEVEL_PRIORITY[minLevel] || LEVEL_PRIORITY.INFO;
  const maxBatchSize = Math.max(1, Number(options.maxBatchSize) || DEFAULT_MAX_BATCH_SIZE);
  const maxQueueSize = Math.max(maxBatchSize, Number(options.maxQueueSize) || DEFAULT_MAX_QUEUE_SIZE);
  const flushIntervalMs = Math.max(500, Number(options.flushIntervalMs) || DEFAULT_FLUSH_INTERVAL_MS);
  const enabled = options.enabled !== undefined ? Boolean(options.enabled) : Boolean(endpointUrl);
  const fetchFn = options.fetchFn || (typeof fetch === 'function' ? fetch.bind(globalThis) : null);
  const getActor = options.getActor || readStoredActor;
  const getRoute = options.getRoute || readCurrentRoute;
  const getNow = options.getNow || (() => new Date().toISOString());

  let queue = [];
  let inFlight = false;
  let timer = null;
  let destroyed = false;
  let uninstallFns = [];

  const enqueue = (level, action, message, meta, extra = {}) => {
    try {
      if (!enabled || destroyed) return false;
      const upper = LEVEL_PRIORITY[String(level || 'INFO').toUpperCase()]
        ? String(level).toUpperCase()
        : 'INFO';
      if (LEVEL_PRIORITY[upper] < minPriority) return false;

      const entry = {
        ts: getNow(),
        level: upper,
        source: 'frontend',
        service,
        action: String(action || 'client_event').slice(0, 80),
        traceId: extra.traceId || generateClientTraceId(),
        status: extra.status || (upper === 'ERROR' ? 'error' : 'ok'),
        route: getRoute(),
        actor: getActor(),
        message: sanitizeLogData(String(message || '')),
        error: extra.error ? sanitizeLogData(extra.error) : undefined,
        meta: meta !== undefined ? sanitizeLogData(meta) : undefined,
      };

      // Ring-buffer cap: drop oldest entry when offline queue overflows
      if (queue.length >= maxQueueSize) {
        queue.shift();
      }
      queue.push(entry);

      if (queue.length >= maxBatchSize) {
        void flush();
      } else {
        scheduleFlush();
      }
      return true;
    } catch {
      return false;
    }
  };

  const scheduleFlush = () => {
    if (destroyed || timer !== null || typeof setTimeout !== 'function') return;
    timer = setTimeout(() => {
      timer = null;
      void flush();
    }, flushIntervalMs);
    if (timer && typeof timer.unref === 'function') {
      timer.unref();
    }
  };

  const clearFlushTimer = () => {
    if (timer !== null && typeof clearTimeout === 'function') {
      clearTimeout(timer);
      timer = null;
    }
  };

  const flush = async ({keepalive = false} = {}) => {
    clearFlushTimer();
    if (!enabled || !endpointUrl || !fetchFn || queue.length === 0) {
      return {ok: true, sent: 0};
    }
    if (inFlight && !keepalive) {
      return {ok: true, sent: 0, deferred: true};
    }

    const batch = queue.splice(0, maxBatchSize);
    inFlight = true;
    try {
      const body = {
        action: 'appendClientLogs',
        ...(apiKey ? {apiKey} : {}),
        logs: batch,
      };
      // text/plain prevents CORS preflight OPTIONS on Google Apps Script
      const res = await fetchFn(endpointUrl, {
        method: 'POST',
        headers: {'Content-Type': 'text/plain;charset=utf-8'},
        body: JSON.stringify(body),
        redirect: 'follow',
        keepalive: Boolean(keepalive),
      });
      if (!res || res.ok === false) {
        throw new Error(`HTTP_${res?.status || 'ERR'}`);
      }
      // Apps Script always returns HTTP 200 even on logical errors ({ok: false, error})
      if (typeof res.json === 'function') {
        const json = await res.json().catch(() => null);
        if (json && json.ok === false) {
          throw new Error(`APPS_SCRIPT_${String(json.error || 'UNKNOWN')}`);
        }
        if (json && json.data && json.data.ok === false) {
          throw new Error(`DRIVE_LOG_${String(json.data.error || 'UNKNOWN')}`);
        }
      }
      return {ok: true, sent: batch.length};
    } catch (err) {
      if (typeof console !== 'undefined' && typeof console.warn === 'function') {
        console.warn('[appLogger] Failed to send logs to Drive:', err?.message || err);
      }
      // Non-blocking: requeue once at front without overflowing maxQueueSize
      const remainingSpace = Math.max(0, maxQueueSize - queue.length);
      if (remainingSpace > 0) {
        queue = batch.slice(-remainingSpace).concat(queue);
      }
      return {ok: false, sent: 0, error: err?.message || String(err)};
    } finally {
      inFlight = false;
      if (!destroyed && queue.length > 0 && !keepalive) {
        scheduleFlush();
      }
    }
  };

  const installGlobalHandlers = (targetWin = typeof window !== 'undefined' ? window : null) => {
    if (!targetWin || typeof targetWin.addEventListener !== 'function') {
      return () => {};
    }

    const onError = (event) => {
      enqueue(
        'ERROR',
        'window:error',
        event?.message || 'Unhandled runtime error',
        {
          filename: event?.filename,
          lineno: event?.lineno,
          colno: event?.colno,
        },
        {error: event?.error},
      );
      void flush();
    };

    const onRejection = (event) => {
      const reason = event?.reason;
      const msg =
        reason instanceof Error
          ? reason.message
          : typeof reason === 'string'
            ? reason
            : 'Unhandled promise rejection';
      enqueue('ERROR', 'window:unhandledrejection', msg, undefined, {
        error: reason,
      });
      void flush();
    };

    const onVisibility = () => {
      if (typeof document !== 'undefined' && document.visibilityState === 'hidden') {
        void flush({keepalive: true});
      }
    };

    const onBeforeUnload = () => {
      void flush({keepalive: true});
    };

    targetWin.addEventListener('error', onError);
    targetWin.addEventListener('unhandledrejection', onRejection);
    if (typeof document !== 'undefined' && typeof document.addEventListener === 'function') {
      document.addEventListener('visibilitychange', onVisibility);
    }
    targetWin.addEventListener('beforeunload', onBeforeUnload);

    const uninstall = () => {
      targetWin.removeEventListener('error', onError);
      targetWin.removeEventListener('unhandledrejection', onRejection);
      if (typeof document !== 'undefined' && typeof document.removeEventListener === 'function') {
        document.removeEventListener('visibilitychange', onVisibility);
      }
      targetWin.removeEventListener('beforeunload', onBeforeUnload);
    };
    uninstallFns.push(uninstall);
    return uninstall;
  };

  const destroy = () => {
    destroyed = true;
    clearFlushTimer();
    uninstallFns.forEach((fn) => fn());
    uninstallFns = [];
    queue = [];
  };

  return {
    debug: (action, message, meta) => enqueue('DEBUG', action, message, meta),
    info: (action, message, meta) => enqueue('INFO', action, message, meta),
    warn: (action, message, meta) => enqueue('WARN', action, message, meta),
    error: (action, message, meta, err) =>
      enqueue('ERROR', action, message, meta, {error: err}),
    audit: (action, message, meta) =>
      enqueue('INFO', action, message, meta, {status: 'audit'}),
    flush,
    installGlobalHandlers,
    getQueueSize: () => queue.length,
    destroy,
  };
}

export const appLogger = createLogger({
  endpointUrl: APP_ENV_CONFIG.authWebAppUrl,
  apiKey: APP_ENV_CONFIG.authApiKey,
  service: 'DeliveryHub-Web',
});
