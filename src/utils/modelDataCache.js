/**
 * Bounded in-memory (RAM-only) LRU + TTL cache for Order Packing model snapshots.
 * Enables instant Stale-While-Revalidate (SWR) model switching without ever
 * persisting A1 / Plan ship business rows to localStorage.
 */
export function createModelDataCache({
  maxEntries = 8,
  ttlMs = 5 * 60 * 1000,
  nowFn = () => Date.now(),
} = {}) {
  const safeMax = Math.max(1, Number(maxEntries) || 8);
  const safeTtl = Math.max(0, Number(ttlMs) || 0);
  const entries = new Map();

  function normalizeKey(modelKey) {
    return String(modelKey || '').trim().toUpperCase();
  }

  function isExpired(entry, now) {
    if (!entry) return true;
    if (safeTtl <= 0) return false;
    return now - entry.cachedAt > safeTtl;
  }

  return {
    get(modelKey) {
      const key = normalizeKey(modelKey);
      if (!key || !entries.has(key)) return null;
      const entry = entries.get(key);
      const now = nowFn();
      if (isExpired(entry, now)) {
        entries.delete(key);
        return null;
      }
      // Refresh LRU position
      entries.delete(key);
      entries.set(key, entry);
      return {
        ...entry,
        a1Rows: Array.isArray(entry.a1Rows) ? [...entry.a1Rows] : [],
        planRows: Array.isArray(entry.planRows) ? [...entry.planRows] : [],
      };
    },

    set(modelKey, data) {
      const key = normalizeKey(modelKey);
      if (!key || !data || typeof data !== 'object') return false;
      const next = {
        a1Rows: Array.isArray(data.a1Rows) ? [...data.a1Rows] : [],
        planRows: Array.isArray(data.planRows) ? [...data.planRows] : [],
        spreadsheetName: String(data.spreadsheetName || ''),
        syncedAt: String(data.syncedAt || ''),
        columnMapping: data.columnMapping || null,
        columnMappingMeta: data.columnMappingMeta || null,
        cachedAt: nowFn(),
      };
      if (entries.has(key)) {
        entries.delete(key);
      }
      entries.set(key, next);
      while (entries.size > safeMax) {
        const oldestKey = entries.keys().next().value;
        entries.delete(oldestKey);
      }
      return true;
    },

    patch(modelKey, partial) {
      const key = normalizeKey(modelKey);
      if (!key || !partial || typeof partial !== 'object' || !entries.has(key)) {
        return false;
      }
      const existing = entries.get(key);
      const now = nowFn();
      if (isExpired(existing, now)) {
        entries.delete(key);
        return false;
      }
      const next = {
        ...existing,
        ...(Array.isArray(partial.a1Rows) ? {a1Rows: [...partial.a1Rows]} : {}),
        ...(Array.isArray(partial.planRows)
          ? {planRows: [...partial.planRows]}
          : {}),
        ...(partial.spreadsheetName !== undefined
          ? {spreadsheetName: String(partial.spreadsheetName || '')}
          : {}),
        ...(partial.syncedAt !== undefined
          ? {syncedAt: String(partial.syncedAt || '')}
          : {}),
        ...(partial.columnMapping !== undefined
          ? {columnMapping: partial.columnMapping}
          : {}),
        ...(partial.columnMappingMeta !== undefined
          ? {columnMappingMeta: partial.columnMappingMeta}
          : {}),
        cachedAt: now,
      };
      entries.delete(key);
      entries.set(key, next);
      return true;
    },

    invalidate(modelKey) {
      if (modelKey === undefined || modelKey === null || modelKey === '') {
        return false;
      }
      return entries.delete(normalizeKey(modelKey));
    },

    clear() {
      entries.clear();
    },

    size() {
      return entries.size;
    },

    has(modelKey) {
      return this.get(modelKey) !== null;
    },
  };
}
