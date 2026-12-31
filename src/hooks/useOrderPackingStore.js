import { useCallback, useEffect, useMemo, useState } from 'react';
import { STORAGE_KEYS } from '../constants/storageKeys';
import {
  buildA1Map,
  buildSummaryMatrix,
  computePlanShipRow,
  createRowId,
  DEFAULT_COLUMN_MAPPING,
  exportOrderPackingWorkbook,
  generateCheckSheetRows,
  normalizeColumnMapping,
  normalizeSkuKey,
  parseFlexibleDate,
  parseNumeric,
  parseOrderPackingFile,
} from '../services/orderPacking';
import {
  appendOrderPackingToSheet,
  fetchOrderPackingSheet,
  pingOrderPackingSheet,
  saveOrderPackingColumnMapping,
} from '../services/orderPackingSync';

const ENV_PACKING_SYNC_CONFIG = {
  webAppUrl: String(import.meta.env.VITE_ORDER_PACKING_WEB_APP_URL || '').trim(),
  apiKey: String(import.meta.env.VITE_ORDER_PACKING_API_KEY || '').trim(),
  a1SheetName: String(import.meta.env.VITE_ORDER_PACKING_A1_SHEET || '').trim(),
  planSheetName: String(import.meta.env.VITE_ORDER_PACKING_PLAN_SHEET || '').trim(),
};

const DEFAULT_PACKING_SYNC_CONFIG = {
  webAppUrl: ENV_PACKING_SYNC_CONFIG.webAppUrl,
  apiKey: ENV_PACKING_SYNC_CONFIG.apiKey,
  a1SheetName: ENV_PACKING_SYNC_CONFIG.a1SheetName || 'A1',
  planSheetName: ENV_PACKING_SYNC_CONFIG.planSheetName || 'Plan ship',
  autoRefreshSec: 60, // 0 = tắt tự động làm mới định kỳ
  refreshOnFocus: true, // tự làm mới khi quay lại tab trình duyệt
  lastSyncedAt: '',
  spreadsheetName: '',
  disconnected: false,
};

function loadInitialSyncConfig() {
  const saved = safeLoadJson(STORAGE_KEYS.ORDER_PACKING_SYNC_CONFIG, {}) || {};
  const manuallyDisconnected = Boolean(saved.disconnected);
  const savedUrl = String(saved.webAppUrl || '').trim();
  const savedKey = String(saved.apiKey || '').trim();
  const savedA1 = String(saved.a1SheetName || '').trim();
  const savedPlan = String(saved.planSheetName || '').trim();

  return {
    ...DEFAULT_PACKING_SYNC_CONFIG,
    ...saved,
    webAppUrl: manuallyDisconnected
      ? ''
      : savedUrl || DEFAULT_PACKING_SYNC_CONFIG.webAppUrl,
    apiKey: savedKey || (manuallyDisconnected ? '' : DEFAULT_PACKING_SYNC_CONFIG.apiKey),
    a1SheetName: savedA1 || DEFAULT_PACKING_SYNC_CONFIG.a1SheetName,
    planSheetName: savedPlan || DEFAULT_PACKING_SYNC_CONFIG.planSheetName,
    disconnected: manuallyDisconnected,
  };
}

function safeRemoveKey(key) {
  try {
    window.localStorage.removeItem(key);
  } catch {
    // ignore storage errors
  }
}

function safeLoadJson(key, fallback) {
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw);
  } catch {
    return fallback;
  }
}

function safeSaveJson(key, value) {
  try {
    window.localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // ignore quota errors
  }
}

export function useOrderPackingStore(showToast) {
  const [syncConfig, setSyncConfig] = useState(() => loadInitialSyncConfig());
  const isLiveDb = Boolean(String(syncConfig.webAppUrl || '').trim());

  const [a1Rows, setA1Rows] = useState(() => {
    const cfg = loadInitialSyncConfig();
    if (String(cfg.webAppUrl || '').trim()) return [];
    return safeLoadJson(STORAGE_KEYS.ORDER_PACKING_A1, []);
  });
  const [stateMeta, setStateMeta] = useState(() => {
    const cfg = loadInitialSyncConfig();
    const isLive = Boolean(String(cfg.webAppUrl || '').trim());
    const saved = safeLoadJson(STORAGE_KEYS.ORDER_PACKING_STATE, null);
    return {
      projectName: saved?.projectName || 'CGY4- P26',
      planRows: !isLive && Array.isArray(saved?.planRows) ? saved.planRows : [],
      pkOverrides:
        saved?.pkOverrides && typeof saved.pkOverrides === 'object'
          ? saved.pkOverrides
          : {},
      lastFileName: isLive ? '' : saved?.lastFileName || '',
    };
  });

  const [isImporting, setIsImporting] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [isAppending, setIsAppending] = useState(false);
  const [isSavingMapping, setIsSavingMapping] = useState(false);
  const [columnMapping, setColumnMapping] = useState(() => {
    const saved = safeLoadJson(STORAGE_KEYS.ORDER_PACKING_COLUMN_MAPPING, null);
    return normalizeColumnMapping(saved?.mapping || DEFAULT_COLUMN_MAPPING);
  });
  const [columnMappingMeta, setColumnMappingMeta] = useState(() => {
    const saved = safeLoadJson(STORAGE_KEYS.ORDER_PACKING_COLUMN_MAPPING, null);
    return {
      source: saved?.meta?.source || (saved?.mapping ? 'local' : 'default'),
      updatedAt: saved?.meta?.updatedAt || '',
      sheetName: saved?.meta?.sheetName || '_AppConfig',
    };
  });
  const [syncStatus, setSyncStatus] = useState(() =>
    String(loadInitialSyncConfig().webAppUrl || '').trim()
      ? 'idle'
      : 'offline',
  ); // 'offline' | 'idle' | 'syncing' | 'connected' | 'error'
  const [syncError, setSyncError] = useState('');
  const [lastImportInfo, setLastImportInfo] = useState(null);

  useEffect(() => {
    safeSaveJson(STORAGE_KEYS.ORDER_PACKING_SYNC_CONFIG, syncConfig);
  }, [syncConfig]);

  // Chỉ lưu A1 và Plan ship vào localStorage khi ở chế độ Offline Excel.
  // Khi đã kết nối Google Sheets Live DB: Google Sheets là nguồn dữ liệu trực tiếp!
  useEffect(() => {
    if (isLiveDb) {
      safeRemoveKey(STORAGE_KEYS.ORDER_PACKING_A1);
      return;
    }
    safeSaveJson(STORAGE_KEYS.ORDER_PACKING_A1, a1Rows);
  }, [a1Rows, isLiveDb]);

  useEffect(() => {
    if (isLiveDb) {
      // Giữ projectName và dữ liệu check kho tạm thời, KHÔNG cache planRows
      safeSaveJson(STORAGE_KEYS.ORDER_PACKING_STATE, {
        projectName: stateMeta.projectName,
        planRows: [],
        pkOverrides: stateMeta.pkOverrides,
        lastFileName: '',
      });
      return;
    }
    safeSaveJson(STORAGE_KEYS.ORDER_PACKING_STATE, stateMeta);
  }, [stateMeta, isLiveDb]);

  const a1Map = useMemo(() => buildA1Map(a1Rows), [a1Rows]);

  const computedPlanRows = useMemo(
    () => stateMeta.planRows.map((row) => computePlanShipRow(row, a1Map)),
    [stateMeta.planRows, a1Map],
  );

  const checkSheetRows = useMemo(
    () => generateCheckSheetRows(computedPlanRows, a1Map, stateMeta.pkOverrides),
    [computedPlanRows, a1Map, stateMeta.pkOverrides],
  );

  const summaryMatrix = useMemo(
    () => buildSummaryMatrix(checkSheetRows),
    [checkSheetRows],
  );

  const stats = useMemo(() => {
    const totalPlanRows = computedPlanRows.length;
    const totalPlanQty = computedPlanRows.reduce(
      (s, r) => s + (Number(r.qty) || 0),
      0,
    );
    const totalPallets = checkSheetRows.length;
    const fullPallets = checkSheetRows.filter((r) => r.isFullPallet).length;
    const nonFullPallets = totalPallets - fullPallets;
    const totalPkQty = checkSheetRows.reduce(
      (s, r) => s + (Number(r.palletQty) || 0),
      0,
    );
    const totalFilledBoxes = checkSheetRows.reduce(
      (s, r) => s + (Number(r.filledBoxes) || 0),
      0,
    );
    const totalEmptyBoxes = checkSheetRows.reduce(
      (s, r) => s + (Number(r.emptyBoxes) || 0),
      0,
    );
    const missingMasterRows = computedPlanRows.filter((r) => r.missingMaster).length;
    const diffQty = Math.round((totalPkQty - totalPlanQty) * 1000) / 1000;

    return {
      totalPlanRows,
      totalPlanQty,
      totalPallets,
      fullPallets,
      nonFullPallets,
      totalPkQty,
      totalFilledBoxes,
      totalEmptyBoxes,
      totalBoxes: totalFilledBoxes + totalEmptyBoxes,
      missingMasterRows,
      diffQty,
      masterCount: a1Rows.length,
    };
  }, [computedPlanRows, checkSheetRows, a1Rows.length]);

  const filterOptions = useMemo(() => {
    const weeks = new Set();
    const dates = new Set();
    const forwarders = new Set();
    const countries = new Set();
    const types = new Set();

    for (const r of computedPlanRows) {
      if (r.week) weeks.add(r.week);
      if (r.shipDate) dates.add(r.shipDate);
      if (r.forwarder) forwarders.add(r.forwarder);
      if (r.country) countries.add(r.country);
      if (r.ncuCu) types.add(r.ncuCu);
    }

    return {
      weeks: [...weeks].sort((a, b) => Number(a.slice(1)) - Number(b.slice(1))),
      dates: [...dates].sort(),
      forwarders: [...forwarders].sort(),
      countries: [...countries].sort(),
      types: [...types].sort(),
    };
  }, [computedPlanRows]);

  // ---------------- Import actions ----------------
  const importExcelFile = useCallback(
    async (file, mode = 'auto') => {
      if (!file) return null;
      setIsImporting(true);
      try {
        // Yield 1 tick so spinner paints smoothly
        await new Promise((r) => setTimeout(r, 20));
        const buffer = await file.arrayBuffer();
        const parsed = parseOrderPackingFile(buffer, file.name);

        let updatedA1 = false;
        let updatedPlan = false;

        if (parsed.a1Rows && parsed.a1Rows.length > 0 && mode !== 'planOnly') {
          setA1Rows(parsed.a1Rows);
          updatedA1 = true;
        }

        if (mode !== 'a1Only' && parsed.planRows.length > 0) {
          setStateMeta((prev) => ({
            ...prev,
            planRows:
              mode === 'append'
                ? [...prev.planRows, ...parsed.planRows]
                : parsed.planRows,
            pkOverrides:
              mode === 'append'
                ? { ...prev.pkOverrides, ...parsed.overrides }
                : parsed.overrides,
            lastFileName: file.name,
          }));
          updatedPlan = true;
        } else if (mode === 'a1Only' && updatedA1) {
          setStateMeta((prev) => ({ ...prev, lastFileName: file.name }));
        }

        const info = {
          fileName: file.name,
          a1Count: parsed.a1Rows?.length || 0,
          a1Duplicates: parsed.a1Duplicates || [],
          planCount: parsed.planRows.length,
          overrideCount: Object.keys(parsed.overrides || {}).length,
          a1SheetName: parsed.a1SheetName,
          planSheetName: parsed.planSheetName,
          pkSheetName: parsed.pkSheetName,
        };
        setLastImportInfo(info);

        if (!updatedA1 && !updatedPlan) {
          showToast?.(
            `Không tìm thấy dữ liệu A1 hoặc Plan ship hợp lệ trong "${file.name}".`,
          );
          return info;
        }

        const parts = [];
        if (updatedA1) {
          parts.push(
            `${parsed.a1Rows.length} SKU từ "${parsed.a1SheetName}"` +
              (parsed.a1Duplicates.length
                ? ` (bỏ qua ${parsed.a1Duplicates.length} trùng)`
                : ''),
          );
        }
        if (updatedPlan) {
          parts.push(
            `${parsed.planRows.length} dòng Plan ship từ "${parsed.planSheetName}"`,
          );
        }
        if (info.overrideCount > 0) {
          parts.push(`giữ lại ${info.overrideCount} dòng check kho`);
        }
        showToast?.(`Đã nạp: ${parts.join(' · ')}.`);
        return info;
      } catch (err) {
        console.error('OrderPacking import error:', err);
        showToast?.(`Lỗi đọc file Excel: ${err?.message || err}`);
        return null;
      } finally {
        setIsImporting(false);
      }
    },
    [showToast],
  );

  // ---------------- Plan ship CRUD ----------------
  const setProjectName = useCallback((projectName) => {
    setStateMeta((prev) => ({ ...prev, projectName }));
  }, []);

  const addOrUpdatePlanRow = useCallback(
    (rowData) => {
      setStateMeta((prev) => {
        const exists = rowData.id
          ? prev.planRows.findIndex((r) => r.id === rowData.id)
          : -1;
        if (exists >= 0) {
          const next = [...prev.planRows];
          next[exists] = { ...next[exists], ...rowData };
          return { ...prev, planRows: next };
        }
        return {
          ...prev,
          planRows: [...prev.planRows, { ...rowData, id: createRowId('ps') }],
        };
      });
      showToast?.(rowData.id ? 'Đã cập nhật dòng Plan ship.' : 'Đã thêm dòng Plan ship mới.');
    },
    [showToast],
  );

  const deletePlanRow = useCallback(
    (id) => {
      setStateMeta((prev) => ({
        ...prev,
        planRows: prev.planRows.filter((r) => r.id !== id),
      }));
      showToast?.('Đã xóa dòng Plan ship.');
    },
    [showToast],
  );

  const clearPlanShip = useCallback(() => {
    setStateMeta((prev) => ({
      ...prev,
      planRows: [],
      pkOverrides: {},
      lastFileName: '',
    }));
    showToast?.('Đã xóa toàn bộ Plan ship & Check sheet PK.');
  }, [showToast]);

  // ---------------- Check sheet PK manual edits ----------------
  const updatePkField = useCallback((overrideKey, field, value) => {
    setStateMeta((prev) => {
      const current = prev.pkOverrides[overrideKey] || {};
      return {
        ...prev,
        pkOverrides: {
          ...prev.pkOverrides,
          [overrideKey]: {
            ...current,
            [field]: value,
          },
        },
      };
    });
  }, []);

  const resetPkOverride = useCallback(
    (overrideKey) => {
      setStateMeta((prev) => {
        if (!prev.pkOverrides[overrideKey]) return prev;
        const next = { ...prev.pkOverrides };
        delete next[overrideKey];
        return { ...prev, pkOverrides: next };
      });
      showToast?.('Đã khôi phục dòng pallet về giá trị chia tự động.');
    },
    [showToast],
  );

  // ---------------- Master A1 CRUD ----------------
  const upsertA1Row = useCallback(
    (rowData) => {
      const key = normalizeSkuKey(rowData.sku);
      if (!key) {
        showToast?.('Vui lòng nhập mã SKU.');
        return false;
      }
      setA1Rows((prev) => {
        const idxById = rowData.id ? prev.findIndex((r) => r.id === rowData.id) : -1;
        if (idxById >= 0) {
          const next = [...prev];
          next[idxById] = { ...next[idxById], ...rowData };
          return next;
        }
        const idxBySku = prev.findIndex((r) => normalizeSkuKey(r.sku) === key);
        if (idxBySku >= 0) {
          const next = [...prev];
          next[idxBySku] = { ...next[idxBySku], ...rowData, id: next[idxBySku].id };
          return next;
        }
        return [
          ...prev,
          { ...rowData, id: createRowId('a1'), tt: prev.length + 1 },
        ];
      });
      showToast?.(`Đã lưu Master A1: ${rowData.sku}`);
      return true;
    },
    [showToast],
  );

  const deleteA1Row = useCallback(
    (id) => {
      setA1Rows((prev) => prev.filter((r) => r.id !== id));
      showToast?.('Đã xóa SKU khỏi Master A1.');
    },
    [showToast],
  );

  // ---------------- Google Sheets Live DB Sync (Apps Script) ----------------
  const saveSyncConfig = useCallback((partial) => {
    setSyncConfig((prev) => {
      const next = { ...prev, ...partial };
      const hasUrl = Boolean(String(next.webAppUrl || '').trim());
      next.disconnected = !hasUrl;
      if (!hasUrl) {
        setSyncStatus('offline');
        setSyncError('');
      }
      return next;
    });
  }, []);

  const disconnectDb = useCallback(() => {
    setSyncConfig((prev) => ({
      ...prev,
      webAppUrl: '',
      lastSyncedAt: '',
      spreadsheetName: '',
      disconnected: true,
    }));
    setSyncStatus('offline');
    setSyncError('');
    showToast?.('Đã ngắt kết nối Google Sheets Live DB (chuyển về chế độ Offline Excel).');
  }, [showToast]);

  const applyRemoteColumnMapping = useCallback((data) => {
    if (!data?.columnMapping) return;
    const meta = data.columnMappingMeta || {};
    if (meta.source === 'sheet') {
      const normalized = normalizeColumnMapping(data.columnMapping);
      const nextMeta = {
        source: 'sheet',
        updatedAt: meta.updatedAt || '',
        sheetName: meta.sheetName || '_AppConfig',
      };
      setColumnMapping(normalized);
      setColumnMappingMeta(nextMeta);
      safeSaveJson(STORAGE_KEYS.ORDER_PACKING_COLUMN_MAPPING, {
        mapping: normalized,
        meta: nextMeta,
      });
    }
  }, []);

  const saveColumnMapping = useCallback(
    async (nextMapping, { saveToGoogleSheets = isLiveDb } = {}) => {
      const normalized = normalizeColumnMapping(nextMapping);
      if (saveToGoogleSheets && isLiveDb) {
        setIsSavingMapping(true);
        try {
          const data = await saveOrderPackingColumnMapping(syncConfig, normalized);
          const savedNorm = normalizeColumnMapping(data.columnMapping || normalized);
          const nextMeta = {
            source: data.columnMappingMeta?.source || 'sheet',
            updatedAt: data.columnMappingMeta?.updatedAt || new Date().toISOString(),
            sheetName: data.columnMappingMeta?.sheetName || '_AppConfig',
          };
          setColumnMapping(savedNorm);
          setColumnMappingMeta(nextMeta);
          safeSaveJson(STORAGE_KEYS.ORDER_PACKING_COLUMN_MAPPING, {
            mapping: savedNorm,
            meta: nextMeta,
          });
          showToast?.(
            `Đã lưu cấu hình cột vào Google Sheets (tab "${nextMeta.sheetName}").`,
          );
          return savedNorm;
        } catch (err) {
          const msg = err?.message || String(err);
          showToast?.(`Lỗi lưu cấu hình cột: ${msg}`);
          throw err;
        } finally {
          setIsSavingMapping(false);
        }
      }

      const nextMeta = {
        source: 'local',
        updatedAt: new Date().toISOString(),
        sheetName: '_AppConfig',
      };
      setColumnMapping(normalized);
      setColumnMappingMeta(nextMeta);
      safeSaveJson(STORAGE_KEYS.ORDER_PACKING_COLUMN_MAPPING, {
        mapping: normalized,
        meta: nextMeta,
      });
      showToast?.('Đã lưu cấu hình cột trên máy này (chế độ Offline).');
      return normalized;
    },
    [isLiveDb, syncConfig, showToast],
  );

  const testSyncConnection = useCallback(
    async (overrideConfig) => {
      const cfg = { ...syncConfig, ...(overrideConfig || {}) };
      const data = await pingOrderPackingSheet(cfg);
      applyRemoteColumnMapping(data);
      setSyncConfig((prev) => ({
        ...prev,
        ...cfg,
        spreadsheetName: data.spreadsheetName || prev.spreadsheetName,
        disconnected: false,
      }));
      return data;
    },
    [syncConfig, applyRemoteColumnMapping],
  );

  const syncFromGoogleSheets = useCallback(
    async ({
      overrideConfig,
      wantA1 = true,
      wantPlan = true,
      planMode = 'replace', // 'replace' | 'append'
      keepCheckOverrides = true,
      silent = false,
    } = {}) => {
      const cfg = { ...syncConfig, ...(overrideConfig || {}) };
      if (!String(cfg.webAppUrl || '').trim()) {
        if (!silent) showToast?.('Chưa cấu hình Web App URL của Google Sheets.');
        return null;
      }
      if (!wantA1 && !wantPlan) {
        if (!silent) showToast?.('Hãy chọn ít nhất 1 sheet (A1 hoặc Plan ship) để tải.');
        return null;
      }

      setIsSyncing(true);
      setSyncStatus('syncing');
      setSyncError('');
      try {
        const data = await fetchOrderPackingSheet(cfg, { wantA1, wantPlan });

        let loadedA1Count = 0;
        let loadedPlanCount = 0;

        if (wantA1 && Array.isArray(data.a1Rows)) {
          const normalizedA1 = data.a1Rows
            .filter((r) => r && String(r.sku || '').trim())
            .map((r, idx) => ({
              id: createRowId('a1'),
              tt: idx + 1,
              model: String(r.model || '').trim(),
              sku: String(r.sku || '').trim(),
              ct: parseNumeric(r.ct, 0),
              boxPerLayer: parseNumeric(r.boxPerLayer, 0),
              layerPerPallet: parseNumeric(r.layerPerPallet, 0),
              boxSize: String(r.boxSize || '').trim(),
              palletSize: String(r.palletSize || '').trim(),
              emptyBoxDim: String(r.emptyBoxDim || '').trim(),
              lidDim: String(r.lidDim || '').trim(),
              sleeveDim: String(r.sleeveDim || '').trim(),
              cornerTop1Dim: String(r.cornerTop1Dim || '').trim(),
              cornerTop2Dim: String(r.cornerTop2Dim || '').trim(),
              cornerSideDim: String(r.cornerSideDim || '').trim(),
            }));
          setA1Rows(normalizedA1);
          loadedA1Count = normalizedA1.length;
        }

        if (wantPlan && Array.isArray(data.planRows)) {
          const normalizedPlan = data.planRows
            .filter((r) => r && (r.sku || r.dn || parseNumeric(r.qty, 0) > 0))
            .map((r) => ({
              id: createRowId('ps'),
              shipDate: parseFlexibleDate(r.shipDate),
              sku: String(r.sku || '').trim(),
              qty: parseNumeric(r.qty, 0),
              dn: String(r.dn || '').trim(),
              remark: String(r.remark || '').trim(),
              country: String(r.country || '').trim().toUpperCase(),
              forwarder: String(r.forwarder || '').trim(),
              ncuCu: String(r.ncuCu || '').trim().toUpperCase(),
            }));

          setStateMeta((prev) => ({
            ...prev,
            planRows:
              planMode === 'append'
                ? [...prev.planRows, ...normalizedPlan]
                : normalizedPlan,
            pkOverrides: keepCheckOverrides ? prev.pkOverrides : {},
            lastFileName: `Google Sheets: ${data.spreadsheetName || 'Order Packing'}`,
          }));
          loadedPlanCount = normalizedPlan.length;
        }

        applyRemoteColumnMapping(data);

        const syncedAt = new Date().toISOString();
        setSyncConfig((prev) => ({
          ...prev,
          ...cfg,
          spreadsheetName: data.spreadsheetName || prev.spreadsheetName,
          lastSyncedAt: syncedAt,
          disconnected: false,
        }));
        setSyncStatus('connected');
        setSyncError('');

        if (!silent) {
          const parts = [];
          if (wantA1) {
            parts.push(
              `${loadedA1Count} SKU từ "${data.a1SheetName || cfg.a1SheetName}"` +
                (data.a1Duplicates?.length
                  ? ` (bỏ qua ${data.a1Duplicates.length} trùng)`
                  : ''),
            );
          }
          if (wantPlan) {
            parts.push(
              `${loadedPlanCount} dòng Plan ship từ "${data.planSheetName || cfg.planSheetName}"`,
            );
          }
          showToast?.(`Đã đồng bộ trực tiếp: ${parts.join(' · ')}.`);
        }
        return {
          ...data,
          loadedA1Count,
          loadedPlanCount,
          syncedAt,
        };
      } catch (err) {
        const msg = err?.message || String(err);
        console.error('OrderPacking Google Sheets sync error:', err);
        setSyncStatus('error');
        setSyncError(msg);
        if (!silent) {
          showToast?.(`Lỗi kết nối Google Sheets: ${msg}`);
        } else {
          return null;
        }
        throw err;
      } finally {
        setIsSyncing(false);
      }
    },
    [syncConfig, showToast, applyRemoteColumnMapping],
  );

  // Tự động fetch dữ liệu trực tiếp từ Google Sheets khi mở app (Live DB)
  useEffect(() => {
    if (!isLiveDb) return;
    syncFromGoogleSheets({ silent: true, wantA1: true, wantPlan: true, planMode: 'replace' });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [syncConfig.webAppUrl, syncConfig.apiKey, syncConfig.a1SheetName, syncConfig.planSheetName]);

  // Tự động làm mới định kỳ (polling) khi bật autoRefreshSec > 0
  useEffect(() => {
    const sec = Number(syncConfig.autoRefreshSec) || 0;
    if (!isLiveDb || sec <= 0) return undefined;
    const timer = window.setInterval(() => {
      if (document.hidden || isSyncing) return;
      syncFromGoogleSheets({ silent: true, wantA1: true, wantPlan: true, planMode: 'replace' });
    }, sec * 1000);
    return () => window.clearInterval(timer);
  }, [isLiveDb, syncConfig.autoRefreshSec, isSyncing, syncFromGoogleSheets]);

  // Tự động làm mới khi người dùng quay lại tab DeliveryHub (VD: sau khi sửa trên Google Sheets)
  useEffect(() => {
    if (!isLiveDb || !syncConfig.refreshOnFocus) return undefined;
    const onVisible = () => {
      if (document.hidden || isSyncing) return;
      const lastMs = syncConfig.lastSyncedAt
        ? new Date(syncConfig.lastSyncedAt).getTime()
        : 0;
      if (Date.now() - lastMs > 5000) {
        syncFromGoogleSheets({ silent: true, wantA1: true, wantPlan: true, planMode: 'replace' });
      }
    };
    document.addEventListener('visibilitychange', onVisible);
    return () => document.removeEventListener('visibilitychange', onVisible);
  }, [isLiveDb, syncConfig.refreshOnFocus, syncConfig.lastSyncedAt, isSyncing, syncFromGoogleSheets]);

  // ---------------- Append DC Shipment -> Plan ship + Check sheet PK ----------------
  const appendFromDcShipment = useCallback(
    async ({ planRows: incomingRows = [], writeToGoogleSheets = true } = {}) => {
      if (!incomingRows.length) {
        showToast?.('Không có dòng dữ liệu DC Shipment nào để thêm.');
        return false;
      }

      const newPlanWithIds = incomingRows.map((r) => ({
        id: createRowId('ps'),
        shipDate: parseFlexibleDate(r.shipDate),
        sku: String(r.sku || '').trim(),
        qty: parseNumeric(r.qty, 0),
        dn: String(r.dn || '').trim(),
        remark: String(r.remark || '').trim(),
        country: String(r.country || '').trim().toUpperCase(),
        forwarder: String(r.forwarder || '').trim(),
        ncuCu: String(r.ncuCu || '').trim().toUpperCase(),
      }));

      const newComputed = newPlanWithIds.map((r) => computePlanShipRow(r, a1Map));
      const newPkRows = generateCheckSheetRows(newComputed, a1Map, {});

      if (writeToGoogleSheets && isLiveDb) {
        setIsAppending(true);
        try {
          const res = await appendOrderPackingToSheet(syncConfig, {
            planRows: newPlanWithIds,
            pkRows: newPkRows.map((p) => ({
              sku: p.sku,
              dn: p.dn,
              palletQty: p.palletQty,
              layer: p.layer,
              remark: p.remark,
            })),
            pkSheetName: columnMapping.pkDest?.sheetName || 'Check sheet PK',
            columnMapping,
          });

          // Cập nhật giao diện ngay lập tức rồi đồng bộ lại từ Google Sheets
          setStateMeta((prev) => ({
            ...prev,
            planRows: [...prev.planRows, ...newPlanWithIds],
          }));

          showToast?.(
            `Đã ghi nối ${res.planAppended} dòng Plan ship (từ dòng ${res.planStartRow})` +
              (res.pkSheetFound
                ? ` & ${res.pkAppended} pallet vào "${res.pkSheetName}" (từ dòng ${res.pkStartRow})`
                : '') +
              ' — giữ nguyên công thức!',
          );

          // Kéo lại dữ liệu live từ Google Sheets để khớp 100%
          syncFromGoogleSheets({
            silent: true,
            wantA1: false,
            wantPlan: true,
            planMode: 'replace',
            keepCheckOverrides: true,
          });
          return true;
        } catch (err) {
          console.error('Append DC Shipment to Google Sheets failed:', err);
          showToast?.(`Lỗi ghi vào Google Sheets: ${err?.message || err}`);
          return false;
        } finally {
          setIsAppending(false);
        }
      }

      // Offline hoặc thêm tạm trên web: nối tiếp vào cuối (KHÔNG xóa dòng cũ)
      setStateMeta((prev) => ({
        ...prev,
        planRows: [...prev.planRows, ...newPlanWithIds],
      }));
      showToast?.(
        `Đã nối thêm ${newPlanWithIds.length} dòng Plan ship & chia thành ${newPkRows.length} pallet trong Check sheet PK.`,
      );
      return true;
    },
    [a1Map, isLiveDb, syncConfig, syncFromGoogleSheets, showToast, columnMapping],
  );

  // ---------------- Export Excel ----------------
  const exportExcel = useCallback(
    async (includeSheets) => {
      if (!computedPlanRows.length && !a1Rows.length) {
        showToast?.('Chưa có dữ liệu để xuất Excel.');
        return;
      }
      setIsExporting(true);
      try {
        const fileName = await exportOrderPackingWorkbook({
          a1Rows,
          planRows: computedPlanRows,
          pkRows: checkSheetRows,
          matrix: summaryMatrix,
          projectName: stateMeta.projectName,
          includeSheets,
        });
        showToast?.(`Đã xuất file Excel: ${fileName}`);
      } catch (err) {
        console.error('Export order packing error:', err);
        showToast?.(`Lỗi xuất Excel: ${err?.message || err}`);
      } finally {
        setIsExporting(false);
      }
    },
    [a1Rows, computedPlanRows, checkSheetRows, summaryMatrix, stateMeta.projectName, showToast],
  );

  return {
    a1Rows,
    planRows: computedPlanRows,
    checkSheetRows,
    summaryMatrix,
    projectName: stateMeta.projectName,
    lastFileName: stateMeta.lastFileName,
    lastImportInfo,
    stats,
    filterOptions,
    isImporting,
    isExporting,
    isSyncing,
    isAppending,
    isSavingMapping,
    isLiveDb,
    syncStatus,
    syncError,
    syncConfig,
    columnMapping,
    columnMappingMeta,
    saveColumnMapping,
    saveSyncConfig,
    disconnectDb,
    testSyncConnection,
    syncFromGoogleSheets,
    appendFromDcShipment,
    importExcelFile,
    setProjectName,
    addOrUpdatePlanRow,
    deletePlanRow,
    clearPlanShip,
    updatePkField,
    resetPkOverride,
    upsertA1Row,
    deleteA1Row,
    exportExcel,
  };
}
