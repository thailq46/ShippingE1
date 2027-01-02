import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { STORAGE_KEYS } from '../constants/storageKeys';
import {
  buildA1Map,
  buildPlanEditChangeParts,
  buildSummaryMatrix,
  computePlanShipRow,
  createRowId,
  DEFAULT_COLUMN_MAPPING,
  exportOrderPackingWorkbook,
  generateCheckSheetRows,
  mergeRemarkForEdit,
  normalizeColumnMapping,
  normalizeSkuKey,
  parseFlexibleDate,
  parseNumeric,
} from '../services/orderPacking';
import {
  appendOrderPackingToSheet,
  deleteA1RowOnSheet,
  fetchOrderPackingModels,
  fetchOrderPackingSheet,
  inspectOrderPackingSpreadsheet,
  pingOrderPackingSheet,
  saveOrderPackingColumnMapping,
  setOrderPackingModelStatus,
  updateOrderPackingRowOnSheet,
  upsertA1RowOnSheet,
  upsertOrderPackingModel,
} from '../services/orderPackingSync';
import {
  DEFAULT_LEGACY_MODEL,
  normalizeModelRecord,
} from '../utils/modelRegistryHelpers';
import {DEFAULT_ORDER_PACKING_CONFIG} from '../config/appConfig';
import {appLogger} from '../utils/logger';
import { createModelDataCache } from '../utils/modelDataCache';
import { createSyncController } from '../utils/syncRaceGuard';

const ENV_PACKING_SYNC_CONFIG = {
  webAppUrl: DEFAULT_ORDER_PACKING_CONFIG.webAppUrl,
  apiKey: DEFAULT_ORDER_PACKING_CONFIG.apiKey,
  a1SheetName: DEFAULT_ORDER_PACKING_CONFIG.a1SheetName,
  planSheetName: DEFAULT_ORDER_PACKING_CONFIG.planSheetName,
};

const DEFAULT_PACKING_SYNC_CONFIG = {
  ...DEFAULT_ORDER_PACKING_CONFIG,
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

export function useOrderPackingStore(showToast, auth) {
  const canEdit = Boolean(auth?.isAdmin);
  const authToken = auth?.token || '';
  const handleAuthError = auth?.handleAuthError;

  const requireAdmin = useCallback(() => {
    if (canEdit) return true;
    showToast?.('Bạn cần đăng nhập tài khoản Admin để chỉnh sửa dữ liệu Order Packing.');
    return false;
  }, [canEdit, showToast]);

  const [syncConfig, setSyncConfig] = useState(() => loadInitialSyncConfig());
  const isLiveDb = Boolean(String(syncConfig.webAppUrl || '').trim());

  // Multi-Project / Multi-Model registry (_Models tab) — cache lightweight metadata only
  const [models, setModels] = useState(() => {
    const cached = safeLoadJson(STORAGE_KEYS.ORDER_PACKING_MODELS_CACHE, null);
    if (Array.isArray(cached) && cached.length > 0) {
      return cached.map(normalizeModelRecord);
    }
    return isLiveDb ? [] : [DEFAULT_LEGACY_MODEL];
  });
  const [activeModelKey, setActiveModelKey] = useState(() => {
    try {
      return (
        window.localStorage.getItem(STORAGE_KEYS.ORDER_PACKING_ACTIVE_MODEL) ||
        ''
      );
    } catch {
      return '';
    }
  });
  const [isLoadingModels, setIsLoadingModels] = useState(isLiveDb);
  const [modelsLoaded, setModelsLoaded] = useState(!isLiveDb);
  const [isSavingModel, setIsSavingModel] = useState(false);
  const syncControllerRef = useRef(null);
  if (!syncControllerRef.current) {
    syncControllerRef.current = createSyncController();
  }
  const modelDataCacheRef = useRef(null);
  if (!modelDataCacheRef.current) {
    modelDataCacheRef.current = createModelDataCache({
      maxEntries: 8,
      ttlMs: 5 * 60 * 1000,
    });
  }
  const lastAutoSyncTargetRef = useRef('');

  useEffect(() => {
    const ctrl = syncControllerRef.current;
    return () => {
      ctrl.cancelActive();
    };
  }, []);

  const activeModel = useMemo(() => {
    if (models.length === 0) return null;
    const exact = models.find((m) => m.modelKey === activeModelKey);
    if (exact) return exact;
    const firstActive = models.find((m) => m.status !== 'archived');
    return firstActive || models[0] || null;
  }, [models, activeModelKey]);

  const effectiveSyncConfig = useMemo(
    () => ({
      ...syncConfig,
      modelKey: activeModel?.modelKey || '',
      spreadsheetId: activeModel?.spreadsheetId || '',
      a1SheetName: activeModel?.a1SheetName || syncConfig.a1SheetName || 'A1',
      planSheetName:
        activeModel?.planSheetName || syncConfig.planSheetName || 'Plan ship',
    }),
    [syncConfig, activeModel],
  );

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
      // Check sheet PK là bảng chỉ đọc tính từ Plan ship -> không giữ pkOverrides cũ ở chế độ Live DB
      pkOverrides:
        !isLive && saved?.pkOverrides && typeof saved.pkOverrides === 'object'
          ? saved.pkOverrides
          : {},
      lastFileName: isLive ? '' : saved?.lastFileName || '',
    };
  });

  const [isExporting, setIsExporting] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [isAppending, setIsAppending] = useState(false);
  const [isSavingA1, setIsSavingA1] = useState(false);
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
      ? 'syncing'
      : 'offline',
  ); // 'offline' | 'idle' | 'syncing' | 'connected' | 'error'
  const [syncError, setSyncError] = useState('');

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
      // Chỉ giữ projectName, KHÔNG cache planRows hay pkOverrides cũ
      safeSaveJson(STORAGE_KEYS.ORDER_PACKING_STATE, {
        projectName: stateMeta.projectName,
        planRows: [],
        pkOverrides: {},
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

  // ---------------- Plan ship CRUD ----------------
  const setProjectName = useCallback(
    (projectName) => {
      if (!requireAdmin()) return;
      setStateMeta((prev) => ({ ...prev, projectName }));
    },
    [requireAdmin],
  );

  const deletePlanRow = useCallback(
    (id) => {
      if (!requireAdmin()) return;
      setStateMeta((prev) => ({
        ...prev,
        planRows: prev.planRows.filter((r) => r.id !== id),
      }));
      showToast?.('Đã xóa dòng Plan ship.');
    },
    [requireAdmin, showToast],
  );

  // ---------------- Check sheet PK manual edits ----------------
  const updatePkField = useCallback(
    (overrideKey, field, value) => {
      if (!requireAdmin()) return;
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
    },
    [requireAdmin],
  );

  const resetPkOverride = useCallback(
    (overrideKey) => {
      if (!requireAdmin()) return;
      setStateMeta((prev) => {
        if (!prev.pkOverrides[overrideKey]) return prev;
        const next = { ...prev.pkOverrides };
        delete next[overrideKey];
        return { ...prev, pkOverrides: next };
      });
      showToast?.('Đã khôi phục dòng pallet về giá trị gốc.');
    },
    [requireAdmin, showToast],
  );

  const savePkRowEdit = useCallback(
    (overrideKey, { remark, palletQty, isSameAsOriginal = false }) => {
      if (!requireAdmin()) return false;
      setStateMeta((prev) => {
        const nextOverrides = { ...prev.pkOverrides };
        if (isSameAsOriginal) {
          const current = nextOverrides[overrideKey];
          if (current) {
            const rest = { ...current };
            delete rest.manualRemark;
            delete rest.palletQtyOverride;
            if (Object.keys(rest).length === 0) {
              delete nextOverrides[overrideKey];
            } else {
              nextOverrides[overrideKey] = rest;
            }
          }
        } else {
          const current = nextOverrides[overrideKey] || {};
          nextOverrides[overrideKey] = {
            ...current,
            manualRemark: remark,
            palletQtyOverride: String(palletQty),
          };
        }
        return { ...prev, pkOverrides: nextOverrides };
      });
      showToast?.(
        isSameAsOriginal
          ? 'Dữ liệu trùng với bản gốc — đã khôi phục mặc định.'
          : 'Đã lưu chỉnh sửa Remark & SL Pallet (O).',
      );
      return true;
    },
    [requireAdmin, showToast],
  );

  // ---------------- Google Sheets Live DB Sync (Apps Script) ----------------
  const saveSyncConfig = useCallback(
    (partial) => {
      if (!requireAdmin()) return;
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
    },
    [requireAdmin],
  );

  const disconnectDb = useCallback(() => {
    if (!requireAdmin()) return;
    modelDataCacheRef.current.clear();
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
  }, [requireAdmin, showToast]);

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
          const data = await saveOrderPackingColumnMapping(
            effectiveSyncConfig,
            normalized,
            authToken,
          );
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
          appLogger.error('orderPacking:saveColumnMapping', err?.message || String(err), {modelKey: activeModel?.modelKey}, err);
          if (!handleAuthError?.(err)) {
            const msg = err?.message || String(err);
            showToast?.(`Lỗi lưu cấu hình cột: ${msg}`);
          }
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
    [isLiveDb, effectiveSyncConfig, showToast, authToken, handleAuthError],
  );

  const loadModels = useCallback(
    async ({ silent = true } = {}) => {
      if (!isLiveDb) {
        setModelsLoaded(true);
        return [DEFAULT_LEGACY_MODEL];
      }
      setIsLoadingModels(true);
      try {
        const data = await fetchOrderPackingModels(syncConfig);
        const normalized = Array.isArray(data?.models) && data.models.length > 0
          ? data.models.map(normalizeModelRecord)
          : [DEFAULT_LEGACY_MODEL];
        setModels(normalized);
        safeSaveJson(STORAGE_KEYS.ORDER_PACKING_MODELS_CACHE, normalized);
        setActiveModelKey((prevKey) => {
          if (normalized.some((m) => m.modelKey === prevKey)) return prevKey;
          const fallback =
            normalized.find((m) => m.status !== 'archived') || normalized[0];
          try {
            window.localStorage.setItem(
              STORAGE_KEYS.ORDER_PACKING_ACTIVE_MODEL,
              fallback.modelKey,
            );
          } catch {
            // ignore
          }
          return fallback.modelKey;
        });
        return normalized;
      } catch (err) {
        if (!String(err?.code || '').includes('UNKNOWN_GET_ACTION') && !silent) {
          showToast?.(`Không tải được danh sách Model: ${err?.message || err}`);
        }
        return [DEFAULT_LEGACY_MODEL];
      } finally {
        setIsLoadingModels(false);
        setModelsLoaded(true);
      }
    },
    [isLiveDb, syncConfig, showToast],
  );

  const inspectModelSpreadsheet = useCallback(
    async (spreadsheetId) => inspectOrderPackingSpreadsheet(syncConfig, spreadsheetId),
    [syncConfig],
  );

  const saveModel = useCallback(
    async (payload) => {
      if (!requireAdmin()) return { ok: false };
      setIsSavingModel(true);
      try {
        const res = await upsertOrderPackingModel(syncConfig, payload, authToken);
        const nextList = Array.isArray(res?.models)
          ? res.models.map(normalizeModelRecord)
          : null;
        if (nextList) {
          setModels(nextList);
          safeSaveJson(STORAGE_KEYS.ORDER_PACKING_MODELS_CACHE, nextList);
        }
        const savedModel = res?.model ? normalizeModelRecord(res.model) : null;
        showToast?.(
          payload.mode === 'update'
            ? `Đã cập nhật Model "${savedModel?.project} · ${savedModel?.modelName}".`
            : `Đã thêm Model "${savedModel?.project} · ${savedModel?.modelName}".`,
        );
        return { ok: true, model: savedModel, models: nextList };
      } catch (err) {
        appLogger.error('orderPacking:saveModel', err?.message || String(err), {mode: payload?.mode, modelKey: payload?.modelKey}, err);
        if (!handleAuthError?.(err)) {
          showToast?.(`Lỗi lưu Model: ${err?.message || err}`);
        }
        return { ok: false, error: err?.message || String(err) };
      } finally {
        setIsSavingModel(false);
      }
    },
    [requireAdmin, syncConfig, authToken, handleAuthError, showToast],
  );

  const toggleModelStatus = useCallback(
    async (modelKey, nextStatus) => {
      if (!requireAdmin()) return false;
      setIsSavingModel(true);
      try {
        const res = await setOrderPackingModelStatus(
          syncConfig,
          modelKey,
          nextStatus,
          authToken,
        );
        const nextList = Array.isArray(res?.models)
          ? res.models.map(normalizeModelRecord)
          : null;
        if (nextList) {
          setModels(nextList);
          safeSaveJson(STORAGE_KEYS.ORDER_PACKING_MODELS_CACHE, nextList);
        }
        showToast?.(
          nextStatus === 'archived'
            ? 'Đã lưu trữ (ẩn) Model khỏi danh sách chọn.'
            : 'Đã khôi phục Model về trạng thái hoạt động.',
        );
        return true;
      } catch (err) {
        appLogger.error('orderPacking:toggleModelStatus', err?.message || String(err), {modelKey, nextStatus}, err);
        if (!handleAuthError?.(err)) {
          showToast?.(`Lỗi cập nhật trạng thái Model: ${err?.message || err}`);
        }
        return false;
      } finally {
        setIsSavingModel(false);
      }
    },
    [requireAdmin, syncConfig, authToken, handleAuthError, showToast],
  );

  const testSyncConnection = useCallback(
    async (overrideConfig) => {
      const cfg = { ...effectiveSyncConfig, ...(overrideConfig || {}) };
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
    [effectiveSyncConfig, applyRemoteColumnMapping],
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
      const cfg = { ...effectiveSyncConfig, ...(overrideConfig || {}) };
      if (!String(cfg.webAppUrl || '').trim()) {
        if (!silent) showToast?.('Chưa cấu hình Web App URL của Google Sheets.');
        return null;
      }
      if (!wantA1 && !wantPlan) {
        if (!silent) showToast?.('Hãy chọn ít nhất 1 sheet (A1 hoặc Plan ship) để tải.');
        return null;
      }

      const token = syncControllerRef.current.start(cfg.modelKey || '');
      setIsSyncing(true);
      setSyncStatus('syncing');
      setSyncError('');
      try {
        const data = await fetchOrderPackingSheet(cfg, {
          wantA1,
          wantPlan,
          signal: token.signal,
        });

        // Bỏ qua response cũ về trễ nếu người dùng đã chuyển sang Model khác hoặc có request mới hơn!
        if (!syncControllerRef.current.isLatest(token.seq, token.modelKey)) {
          return null;
        }

        let loadedA1Count = 0;
        let loadedPlanCount = 0;
        let cachedA1Rows = null;
        let cachedPlanRows = null;

        if (wantA1 && Array.isArray(data.a1Rows)) {
          const normalizedA1 = data.a1Rows
            .filter((r) => r && String(r.sku || '').trim())
            .map((r, idx) => {
              const rowNum = Number(r.sheetRowNumber) || 0;
              const skuStr = String(r.sku || '').trim();
              const stableId = rowNum
                ? `a1_r${rowNum}_${skuStr.toUpperCase()}`
                : createRowId('a1');
              return {
                id: stableId,
                sheetRowNumber: rowNum,
                tt: idx + 1,
                model: String(r.model || '').trim(),
                sku: skuStr,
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
            };
          });
          setA1Rows(normalizedA1);
          cachedA1Rows = normalizedA1;
          loadedA1Count = normalizedA1.length;
        }

        if (wantPlan && Array.isArray(data.planRows)) {
          const normalizedPlan = data.planRows
            .filter((r) => r && (r.sku || r.dn || parseNumeric(r.qty, 0) > 0))
            .map((r) => {
              const rowNum = Number(r.sheetRowNumber) || 0;
              const skuKey = String(r.sku || '').trim().toUpperCase();
              const dnKey = String(r.dn || '').trim();
              const stableId = rowNum
                ? `ps_r${rowNum}_${skuKey}_${dnKey}`
                : createRowId('ps');
              return {
                id: stableId,
                sheetRowNumber: rowNum,
                shipDate: parseFlexibleDate(r.shipDate),
                sku: String(r.sku || '').trim(),
                qty: parseNumeric(r.qty, 0),
                dn: dnKey,
                remark: String(r.remark || '').trim(),
                country: String(r.country || '').trim().toUpperCase(),
                forwarder: String(r.forwarder || '').trim(),
                ncuCu: String(r.ncuCu || '').trim().toUpperCase(),
              };
            });

          setStateMeta((prev) => ({
            ...prev,
            planRows:
              planMode === 'append'
                ? [...prev.planRows, ...normalizedPlan]
                : normalizedPlan,
            pkOverrides: isLiveDb ? {} : keepCheckOverrides ? prev.pkOverrides : {},
            lastFileName: `Google Sheets: ${data.spreadsheetName || 'Order Packing'}`,
          }));
          if (planMode === 'replace') {
            cachedPlanRows = normalizedPlan;
          }
          loadedPlanCount = normalizedPlan.length;
        }

        applyRemoteColumnMapping(data);

        const syncedAt = new Date().toISOString();
        const remoteMapping = data?.columnMapping && data?.columnMappingMeta?.source === 'sheet'
          ? normalizeColumnMapping(data.columnMapping)
          : null;
        const remoteMappingMeta = remoteMapping
          ? {
              source: 'sheet',
              updatedAt: data.columnMappingMeta?.updatedAt || '',
              sheetName: data.columnMappingMeta?.sheetName || '_AppConfig',
            }
          : null;
        if (token.modelKey && planMode === 'replace') {
          if (cachedA1Rows && cachedPlanRows) {
            modelDataCacheRef.current.set(token.modelKey, {
              a1Rows: cachedA1Rows,
              planRows: cachedPlanRows,
              spreadsheetName: data.spreadsheetName || '',
              syncedAt,
              columnMapping: remoteMapping,
              columnMappingMeta: remoteMappingMeta,
            });
          } else if (cachedA1Rows || cachedPlanRows) {
            modelDataCacheRef.current.patch(token.modelKey, {
              ...(cachedA1Rows ? { a1Rows: cachedA1Rows } : {}),
              ...(cachedPlanRows ? { planRows: cachedPlanRows } : {}),
              spreadsheetName: data.spreadsheetName || '',
              syncedAt,
              ...(remoteMapping ? { columnMapping: remoteMapping, columnMappingMeta: remoteMappingMeta } : {}),
            });
          }
        }
        setSyncConfig((prev) => ({
          ...prev,
          spreadsheetName: data.spreadsheetName || '',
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
        // Nếu request cũ bị abort hoặc đã lỗi thời khi chuyển Model -> bỏ qua im lặng (không báo lỗi giả!)
        if (
          err?.name === 'AbortError' ||
          !syncControllerRef.current.isLatest(token.seq, token.modelKey)
        ) {
          return null;
        }
        const msg = err?.message || String(err);
        console.error('OrderPacking Google Sheets sync error:', err);
        appLogger.error(
          'orderPacking:sync',
          msg,
          {
            modelKey: token.modelKey,
            code: err?.code,
            silent: Boolean(silent),
          },
          err,
        );
        void appLogger.flush();
        setSyncStatus('error');
        setSyncError(msg);
        if (!silent) {
          showToast?.(`Lỗi kết nối Google Sheets: ${msg}`);
        } else {
          return null;
        }
        throw err;
      } finally {
        // Chỉ tắt loading spinner nếu đây vẫn là request mới nhất!
        if (syncControllerRef.current.finish(token.seq)) {
          setIsSyncing(false);
        }
      }
    },
    [effectiveSyncConfig, showToast, applyRemoteColumnMapping],
  );

  const switchModel = useCallback(
    async (nextKey, explicitModel = null) => {
      const target = explicitModel || models.find((m) => m.modelKey === nextKey);
      if (!target) return false;
      const isSameModel = target.modelKey === activeModelKey;

      // 1. Hủy ngay request cũ đang bay & vô hiệu hóa mọi response cũ về trễ (zero flash!)
      syncControllerRef.current.cancelActive(target.modelKey);

      // 2. SWR RAM Cache: nếu đã xem Model này trong phiên hiện tại -> hiển thị tức thì (<50ms)
      //    rồi đồng bộ ngầm lại từ Google Sheets qua thanh loading mỏng ở đầu bảng.
      const cached = isLiveDb
        ? modelDataCacheRef.current.get(target.modelKey)
        : null;
      if (cached) {
        setA1Rows(cached.a1Rows);
        setStateMeta((prev) => ({
          ...prev,
          projectName: `${target.project} - ${target.modelName}`,
          planRows: cached.planRows,
          pkOverrides: {},
        }));
        if (cached.columnMapping) {
          setColumnMapping(cached.columnMapping);
          setColumnMappingMeta(
            cached.columnMappingMeta || {
              source: 'sheet',
              updatedAt: '',
              sheetName: '_AppConfig',
            },
          );
        }
        setSyncConfig((prev) => ({
          ...prev,
          spreadsheetName: cached.spreadsheetName || '',
          lastSyncedAt: cached.syncedAt || '',
        }));
      } else {
        // Cache miss: xóa sạch dữ liệu cũ + tên file cũ ngay lập tức
        setA1Rows([]);
        setStateMeta((prev) => ({
          ...prev,
          projectName: `${target.project} - ${target.modelName}`,
          planRows: [],
          pkOverrides: {},
        }));
        setColumnMapping(DEFAULT_COLUMN_MAPPING);
        setColumnMappingMeta({ source: 'default', updatedAt: '', sheetName: '_AppConfig' });
        setSyncConfig((prev) => ({
          ...prev,
          spreadsheetName: '',
          lastSyncedAt: '',
        }));
      }
      if (isLiveDb) {
        setIsSyncing(true);
        setSyncStatus('syncing');
        setSyncError('');
      }

      setActiveModelKey(target.modelKey);
      try {
        window.localStorage.setItem(
          STORAGE_KEYS.ORDER_PACKING_ACTIVE_MODEL,
          target.modelKey,
        );
      } catch {
        // ignore
      }

      // 3. Nếu chuyển sang model khác, để DUY NHẤT 1 useEffect bên dưới gọi fetch (tránh double-fetch!).
      //    Nếu người dùng chọn lại đúng model hiện tại thì chủ động tải lại 1 lần.
      if (isSameModel && isLiveDb) {
        await syncFromGoogleSheets({
          overrideConfig: {
            ...syncConfig,
            modelKey: target.modelKey,
            spreadsheetId: target.spreadsheetId || '',
            a1SheetName: target.a1SheetName || 'A1',
            planSheetName: target.planSheetName || 'Plan ship',
          },
          wantA1: true,
          wantPlan: true,
          planMode: 'replace',
          silent: false,
        });
      }
      return true;
    },
    [models, activeModelKey, isLiveDb, syncConfig, syncFromGoogleSheets],
  );

  // Khi cache đã có activeModel hợp lệ (từ lần mở trước), chạy SONG SONG listModels & load để giảm ~50% thời gian F5!
  // Khi cold visit chưa có cache, vẫn đợi loadModels() trước để tránh load nhầm CGY4 rồi abort.
  const hasCachedActiveModel = Boolean(isLiveDb && activeModel?.spreadsheetId);

  useEffect(() => {
    if (!isLiveDb) {
      lastAutoSyncTargetRef.current = '';
      setModelsLoaded(true);
      return;
    }
    modelDataCacheRef.current.clear();
    lastAutoSyncTargetRef.current = '';
    setModelsLoaded(false);
    setSyncStatus('syncing');
    loadModels({ silent: true });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [syncConfig.webAppUrl, syncConfig.apiKey]);

  // Tự động fetch dữ liệu trực tiếp từ Google Sheets khi mở app hoặc đổi Model (Live DB).
  // De-dup bằng targetKey để khi loadModels() xong và trả về đúng model đang cache thì KHÔNG double-fetch!
  useEffect(() => {
    if (!isLiveDb || (!modelsLoaded && !hasCachedActiveModel)) return;
    const targetKey = [
      effectiveSyncConfig.webAppUrl,
      effectiveSyncConfig.spreadsheetId,
      effectiveSyncConfig.a1SheetName,
      effectiveSyncConfig.planSheetName,
    ].join('|');
    if (lastAutoSyncTargetRef.current === targetKey) return;
    lastAutoSyncTargetRef.current = targetKey;
    syncFromGoogleSheets({ silent: true, wantA1: true, wantPlan: true, planMode: 'replace' });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    modelsLoaded,
    hasCachedActiveModel,
    effectiveSyncConfig.webAppUrl,
    effectiveSyncConfig.apiKey,
    effectiveSyncConfig.spreadsheetId,
    effectiveSyncConfig.a1SheetName,
    effectiveSyncConfig.planSheetName,
  ]);

  // ---------------- Append DC Shipment -> Plan ship + Check sheet PK ----------------
  const appendFromDcShipment = useCallback(
    async ({
      planRows: incomingRows = [],
      writeToGoogleSheets = true,
      source = 'dcImport',
    } = {}) => {
      if (source !== 'dcImport' && !requireAdmin()) {
        return false;
      }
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
          const res = await appendOrderPackingToSheet(effectiveSyncConfig, {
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
            source,
            authToken,
          });

          // Cập nhật giao diện ngay lập tức rồi vô hiệu hóa cache RAM và đồng bộ lại từ Google Sheets
          modelDataCacheRef.current.invalidate(activeModel?.modelKey);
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
          if (!handleAuthError?.(err)) {
            showToast?.(`Lỗi ghi vào Google Sheets: ${err?.message || err}`);
          }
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
    [
      a1Map,
      isLiveDb,
      syncConfig,
      syncFromGoogleSheets,
      showToast,
      columnMapping,
      requireAdmin,
      authToken,
      handleAuthError,
    ],
  );

  const addOrUpdatePlanRow = useCallback(
    async (rowData, originalSnapshot = null, { forceOverwrite = false } = {}) => {
      if (!requireAdmin()) return false;
      if (rowData.id) {
        let prevRow = stateMeta.planRows.find((r) => r.id === rowData.id) || null;
        if (!prevRow && originalSnapshot) {
          const snapSku = String(originalSnapshot.sku || '').trim().toUpperCase();
          const snapDn = String(originalSnapshot.dn || '').trim();
          prevRow =
            stateMeta.planRows.find(
              (r) =>
                String(r.sku || '').trim().toUpperCase() === snapSku &&
                String(r.dn || '').trim() === snapDn,
            ) || originalSnapshot;
        }
        if (!prevRow) {
          showToast?.('Không tìm thấy dòng Plan ship cần sửa.');
          return false;
        }

        const changeParts = buildPlanEditChangeParts(prevRow, rowData);
        const mergedRemark = mergeRemarkForEdit(
          prevRow.remark,
          rowData.remark,
          changeParts,
        );
        const updatedClean = {
          ...prevRow,
          ...rowData,
          remark: mergedRemark,
        };
        const updatedComputed = computePlanShipRow(updatedClean, a1Map);
        const nextPkRows = generateCheckSheetRows([updatedComputed], a1Map, {});

        if (isLiveDb) {
          setIsAppending(true);
          try {
            const res = await updateOrderPackingRowOnSheet(effectiveSyncConfig, {
              originalMatch: {
                sku: prevRow.sku,
                dn: prevRow.dn,
                shipDate: prevRow.shipDate,
                qty: prevRow.qty,
                country: prevRow.country,
                forwarder: prevRow.forwarder,
                remark: prevRow.remark,
                rowNumber: prevRow.sheetRowNumber || 0,
                expected: {
                  shipDate: prevRow.shipDate || '',
                  sku: prevRow.sku || '',
                  qty: Number(prevRow.qty) || 0,
                  dn: prevRow.dn || '',
                  remark: prevRow.remark || '',
                  country: prevRow.country || '',
                  forwarder: prevRow.forwarder || '',
                  ncuCu: prevRow.ncuCu || '',
                },
              },
              forceOverwrite: Boolean(forceOverwrite),
              updatedRow: {
                shipDate: updatedClean.shipDate,
                sku: updatedClean.sku,
                qty: updatedClean.qty,
                dn: updatedClean.dn,
                remark: rowData.remark, // để backend tự merge với remark thực tế đang giữ lock!
                country: updatedClean.country,
                forwarder: updatedClean.forwarder,
                ncuCu: updatedClean.ncuCu,
              },
              pkRows: nextPkRows.map((p) => ({
                sku: p.sku,
                dn: p.dn,
                palletQty: p.palletQty,
              })),
              pkSheetName: columnMapping.pkDest?.sheetName || 'Check sheet PK',
              columnMapping,
              authToken,
            });

            const finalRemark =
              res.mergedRemark !== undefined ? res.mergedRemark : mergedRemark;
            modelDataCacheRef.current.invalidate(activeModel?.modelKey);
            setStateMeta((prev) => ({
              ...prev,
              pkOverrides: {},
              planRows: prev.planRows.map((r) =>
                r.id === rowData.id
                  ? {
                      ...updatedClean,
                      remark: finalRemark,
                      sheetRowNumber: res.planRowNumber || r.sheetRowNumber,
                    }
                  : r,
              ),
            }));

            const pkInfo = res.pkResult || {};
            const pkMsg = pkInfo.synced
              ? ` · PK: ${pkInfo.action === 'expand' ? `chèn thêm ${pkInfo.inserted} dòng` : pkInfo.action === 'shrink' ? `xóa ${pkInfo.deleted} dòng thừa` : pkInfo.action === 'append' ? `nối ${pkInfo.inserted} dòng` : 'cập nhật tại chỗ'}`
              : pkInfo.reason === 'AMBIGUOUS_DUPLICATE_SKU_DN'
                ? ` · Lưu ý: Check sheet PK chưa tự đồng bộ vì có ${pkInfo.duplicateCount || 2} dòng trùng SKU + DN (đã bảo vệ dòng anh em).`
                : '';
            showToast?.(
              `Đã cập nhật dòng ${res.planRowNumber} trên Google Sheets${pkMsg}!`,
            );

            syncFromGoogleSheets({
              silent: true,
              wantA1: false,
              wantPlan: true,
              planMode: 'replace',
              keepCheckOverrides: true,
            });
            return true;
          } catch (err) {
            if (err?.code === 'ROW_CONFLICT') {
              return { ok: false, conflict: err.conflict || null };
            }
            console.error('Update Plan ship row on Google Sheets failed:', err);
            if (!handleAuthError?.(err)) {
              showToast?.(`Lỗi cập nhật Google Sheets: ${err?.message || err}`);
            }
            return false;
          } finally {
            setIsAppending(false);
          }
        }

        // Offline mode: cập nhật cục bộ và tự chia lại pallet
        setStateMeta((prev) => ({
          ...prev,
          planRows: prev.planRows.map((r) =>
            r.id === rowData.id ? updatedClean : r,
          ),
        }));
        showToast?.('Đã cập nhật dòng Plan ship và tính lại Check sheet PK.');
        return true;
      }

      // Thêm mới: luôn ghi nối vào dòng cuối cùng tiếp theo trên Google Sheets (bắt buộc quyền Admin!)
      return appendFromDcShipment({
        planRows: [rowData],
        writeToGoogleSheets: isLiveDb,
        source: 'manual',
      });
    },
    [
      requireAdmin,
      stateMeta.planRows,
      a1Map,
      isLiveDb,
      syncConfig,
      columnMapping,
      authToken,
      syncFromGoogleSheets,
      handleAuthError,
      appendFromDcShipment,
      showToast,
    ],
  );

  // ---------------- Master A1 CRUD (Admin only + Google Sheets DB sync) ----------------
  const upsertA1Row = useCallback(
    async (rowData, originalSnapshot = null, { forceOverwrite = false } = {}) => {
      if (!requireAdmin()) return false;
      const isEdit = Boolean(rowData.id);
      const prevRow = isEdit
        ? a1Rows.find((r) => r.id === rowData.id) ||
          (originalSnapshot
            ? a1Rows.find(
                (r) =>
                  normalizeSkuKey(r.sku) === normalizeSkuKey(originalSnapshot.sku),
              ) || originalSnapshot
            : null)
        : null;

      if (isEdit && !prevRow) {
        showToast?.('Không tìm thấy SKU cần sửa trong Master A1.');
        return false;
      }

      if (isLiveDb) {
        setIsSavingA1(true);
        try {
          const res = await upsertA1RowOnSheet(effectiveSyncConfig, {
            mode: isEdit ? 'update' : 'create',
            originalMatch: prevRow
              ? {
                  sku: prevRow.sku,
                  rowNumber: prevRow.sheetRowNumber || 0,
                  expected: {
                    model: prevRow.model || '',
                    sku: prevRow.sku || '',
                    ct: Number(prevRow.ct) || 0,
                    boxPerLayer: Number(prevRow.boxPerLayer) || 0,
                    layerPerPallet: Number(prevRow.layerPerPallet) || 0,
                    boxSize: prevRow.boxSize || '',
                    palletSize: prevRow.palletSize || '',
                    emptyBoxDim: prevRow.emptyBoxDim || '',
                    lidDim: prevRow.lidDim || '',
                    sleeveDim: prevRow.sleeveDim || '',
                    cornerTop1Dim: prevRow.cornerTop1Dim || '',
                    cornerTop2Dim: prevRow.cornerTop2Dim || '',
                    cornerSideDim: prevRow.cornerSideDim || '',
                  },
                }
              : {},
            rowData,
            authToken,
            forceOverwrite: Boolean(forceOverwrite),
          });
          showToast?.(
            isEdit
              ? `Đã cập nhật SKU "${res.item.sku}" (dòng ${res.rowNumber}) trên Google Sheets!`
              : `Đã thêm SKU "${res.item.sku}" vào dòng ${res.rowNumber} trên Google Sheets!`,
          );
          modelDataCacheRef.current.invalidate(activeModel?.modelKey);
          await syncFromGoogleSheets({
            silent: true,
            wantA1: true,
            wantPlan: false,
          });
          return true;
        } catch (err) {
          if (err?.code === 'ROW_CONFLICT') {
            return { ok: false, conflict: err.conflict || null };
          }
          console.error('Upsert A1 row failed:', err);
          if (!handleAuthError?.(err)) {
            showToast?.(`Lỗi lưu Master A1: ${err?.message || err}`);
          }
          return false;
        } finally {
          setIsSavingA1(false);
        }
      }

      // Offline fallback
      const key = normalizeSkuKey(rowData.sku);
      if (!key) {
        showToast?.('Vui lòng nhập mã SKU.');
        return false;
      }
      setA1Rows((prev) => {
        if (isEdit) {
          return prev.map((r) =>
            r.id === rowData.id ? { ...r, ...rowData } : r,
          );
        }
        return [
          ...prev,
          { ...rowData, id: createRowId('a1'), tt: prev.length + 1 },
        ];
      });
      showToast?.(`Đã lưu Master A1: ${rowData.sku}`);
      return true;
    },
    [
      requireAdmin,
      a1Rows,
      isLiveDb,
      syncConfig,
      authToken,
      syncFromGoogleSheets,
      handleAuthError,
      showToast,
    ],
  );

  const deleteA1Row = useCallback(
    async (targetRow) => {
      if (!requireAdmin()) return false;
      const row =
        typeof targetRow === 'string'
          ? a1Rows.find((r) => r.id === targetRow)
          : targetRow;
      if (!row) {
        showToast?.('Không tìm thấy SKU cần xóa.');
        return false;
      }

      if (isLiveDb) {
        setIsSavingA1(true);
        try {
          const res = await deleteA1RowOnSheet(effectiveSyncConfig, {
            targetMatch: {
              sku: row.sku,
              rowNumber: row.sheetRowNumber || 0,
            },
            authToken,
          });
          showToast?.(
            `Đã xóa SKU "${res.deletedSku}" (dòng ${res.deletedRowNumber}) trên Google Sheets!`,
          );
          modelDataCacheRef.current.invalidate(activeModel?.modelKey);
          await syncFromGoogleSheets({
            silent: true,
            wantA1: true,
            wantPlan: false,
          });
          return true;
        } catch (err) {
          console.error('Delete A1 row failed:', err);
          if (!handleAuthError?.(err)) {
            showToast?.(`Lỗi xóa Master A1: ${err?.message || err}`);
          }
          return false;
        } finally {
          setIsSavingA1(false);
        }
      }

      setA1Rows((prev) => prev.filter((r) => r.id !== row.id));
      showToast?.(`Đã xóa SKU "${row.sku}" khỏi Master A1.`);
      return true;
    },
    [
      requireAdmin,
      a1Rows,
      isLiveDb,
      syncConfig,
      authToken,
      syncFromGoogleSheets,
      handleAuthError,
      showToast,
    ],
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
    stats,
    filterOptions,
    isExporting,
    isSyncing,
    isAppending,
    isSavingA1,
    isSavingMapping,
    isLoadingModels,
    isSavingModel,
    isLiveDb,
    canEdit,
    syncStatus,
    syncError,
    syncConfig: effectiveSyncConfig,
    models,
    activeModel,
    modelsLoaded,
    activeModelKey: activeModel?.modelKey || activeModelKey,
    loadModels,
    switchModel,
    inspectModelSpreadsheet,
    saveModel,
    toggleModelStatus,
    columnMapping,
    columnMappingMeta,
    saveColumnMapping,
    saveSyncConfig,
    disconnectDb,
    testSyncConnection,
    syncFromGoogleSheets,
    appendFromDcShipment,
    setProjectName,
    addOrUpdatePlanRow,
    deletePlanRow,
    updatePkField,
    savePkRowEdit,
    resetPkOverride,
    upsertA1Row,
    deleteA1Row,
    exportExcel,
  };
}
