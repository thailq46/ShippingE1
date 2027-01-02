import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {INITIAL_TEMPLATES} from '../constants/carriers';
import {
  DEFAULT_PAGE_SETUP,
  DEFAULT_SHIPMENT_COLUMN_CONFIG,
  STORAGE_KEYS,
} from '../constants/storageKeys';
import {
  parseShipmentWorkbookAsync,
  validateColumnConfig,
} from '../services/shipmentImporter';
import {
  applyShipmentIndexToTrips,
  buildShipmentIndex,
  computeModelTotalsForTrip,
} from '../services/shipmentMatcher';
import {parseTruckInfoWorkbook} from '../services/truckInfoImporter';
import {createBlankTrip} from '../utils/blankTrip';
import {dateFromInputValue, dateToInputValue} from '../utils/format';
import {computeDashboardStats} from '../utils/tripMetrics';

function loadInitialColumnConfig() {
  try {
    const saved = window.localStorage.getItem(
      STORAGE_KEYS.SHIPMENT_COLUMN_CONFIG,
    );
    if (saved) {
      return validateColumnConfig(JSON.parse(saved));
    }
  } catch {
    // fall back to defaults
  }
  return {...DEFAULT_SHIPMENT_COLUMN_CONFIG};
}

function loadInitialDefaultSignature() {
  try {
    const saved = window.localStorage.getItem(
      STORAGE_KEYS.DEFAULT_WAREHOUSE_SIGNATURE,
    );
    if (!saved) return null;
    const parsed = JSON.parse(saved);
    if (
      parsed &&
      ((parsed.mode === 'draw' && parsed.dataUrl) ||
        (parsed.mode === 'text' && String(parsed.text || '').trim()))
    ) {
      return parsed;
    }
  } catch {
    // fall back to null
  }
  return null;
}

function normalizeMarginValue(value) {
  const n = Number(value);
  if (!Number.isFinite(n)) return 0;
  return Math.max(0, Math.min(3, Math.round(n * 100) / 100));
}

export function normalizePageSetup(raw) {
  const src = raw && typeof raw === 'object' ? raw : {};
  return {
    orientation: src.orientation === 'landscape' ? 'landscape' : 'portrait',
    fitToOnePage:
      src.fitToOnePage === undefined ? true : Boolean(src.fitToOnePage),
    top: normalizeMarginValue(src.top ?? DEFAULT_PAGE_SETUP.top),
    bottom: normalizeMarginValue(src.bottom ?? DEFAULT_PAGE_SETUP.bottom),
    left: normalizeMarginValue(src.left ?? DEFAULT_PAGE_SETUP.left),
    right: normalizeMarginValue(src.right ?? DEFAULT_PAGE_SETUP.right),
    header: normalizeMarginValue(src.header ?? DEFAULT_PAGE_SETUP.header),
    footer: normalizeMarginValue(src.footer ?? DEFAULT_PAGE_SETUP.footer),
    centerHorizontally:
      src.centerHorizontally === undefined
        ? DEFAULT_PAGE_SETUP.centerHorizontally
        : Boolean(src.centerHorizontally),
    centerVertically:
      src.centerVertically === undefined
        ? DEFAULT_PAGE_SETUP.centerVertically
        : Boolean(src.centerVertically),
  };
}

function loadInitialPageSetup() {
  try {
    const saved = window.localStorage.getItem(STORAGE_KEYS.PRINT_PAGE_SETUP);
    if (saved) return normalizePageSetup(JSON.parse(saved));
  } catch {
    // fall back to defaults
  }
  return {...DEFAULT_PAGE_SETUP};
}

export function useDeliveryStore(showToast, templateManager) {
  const [templates, setTemplates] = useState(INITIAL_TEMPLATES);
  const [trips, setTrips] = useState([]);
  const [selectedTripId, setSelectedTripId] = useState(null);
  const [shipmentFiles, setShipmentFiles] = useState([]);
  const [columnConfig, setColumnConfig] = useState(loadInitialColumnConfig);
  const [pageSetup, setPageSetup] = useState(loadInitialPageSetup);
  const [defaultSignature, setDefaultSignature] = useState(
    loadInitialDefaultSignature,
  );
  const [forwarderFilter, setForwarderFilter] = useState('ALL');
  const [searchKeyword, setSearchKeyword] = useState('');
  const [truckStatus, setTruckStatus] = useState({
    message: 'Chưa có file TRUCK INFO',
    detail: 'Biên bản đang để trống',
    state: 'ready',
  });
  const [isImportingTruck, setIsImportingTruck] = useState(false);
  const [isImportingShipment, setIsImportingShipment] = useState(false);
  const [tripDrafts, setTripDrafts] = useState({});
  const [editHistory, setEditHistory] = useState({});
  const shipmentFilesRef = useRef([]);
  const tripsRef = useRef([]);
  const templateManagerRef = useRef(templateManager);
  tripsRef.current = trips;
  shipmentFilesRef.current = shipmentFiles;
  templateManagerRef.current = templateManager;

  const filteredTrips = useMemo(() => {
    const kw = searchKeyword.trim().toLowerCase();
    return trips.filter((trip) => {
      const matchFwd =
        forwarderFilter === 'ALL' ||
        trip.templateFamilyId === forwarderFilter ||
        trip.forwarder.toLowerCase() === forwarderFilter.toLowerCase();
      const matchKey =
        !kw ||
        (trip.plate || '').toLowerCase().includes(kw) ||
        (trip.forwarder || '').toLowerCase().includes(kw) ||
        (trip.displayForwarder || '').toLowerCase().includes(kw) ||
        trip.rows.some((r) => (r.inv || '').toLowerCase().includes(kw));
      return matchFwd && matchKey;
    });
  }, [trips, forwarderFilter, searchKeyword]);

  const activeTrip = useMemo(() => {
    const found = filteredTrips.find((t) => t.id === selectedTripId);
    if (found) return found;
    if (filteredTrips.length > 0 && forwarderFilter === 'ALL') {
      return trips.find((t) => t.id === selectedTripId) || filteredTrips[0];
    }
    return filteredTrips[0] || null;
  }, [filteredTrips, trips, selectedTripId, forwarderFilter]);

  const previewTrip = useMemo(() => {
    if (activeTrip) return activeTrip;
    const blank = createBlankTrip(forwarderFilter);
    const tm = templateManagerRef.current;
    if (tm && forwarderFilter !== 'ALL') {
      const family =
        tm.getFamilyById?.(forwarderFilter) ||
        tm.matchFamilyByForwarder?.(forwarderFilter);
      if (family) {
        return {
          ...blank,
          forwarder: family.name,
          displayForwarder: family.name,
          templateFile: family.name,
          templateFamilyId: family.familyId,
          templateVersionId: family.activeVersionId,
        };
      }
    }
    return blank;
  }, [activeTrip, forwarderFilter]);

  const modelTotals = useMemo(
    () => computeModelTotalsForTrip(trips, activeTrip?.id || selectedTripId),
    [trips, activeTrip, selectedTripId],
  );

  const dashboardStats = useMemo(
    () =>
      computeDashboardStats(
        trips,
        shipmentFiles,
        templateManager?.families || templates,
        defaultSignature,
      ),
    [
      trips,
      shipmentFiles,
      templateManager?.families,
      templates,
      defaultSignature,
    ],
  );

  const hasUnsavedDrafts = useMemo(
    () =>
      Object.values(tripDrafts).some(
        (d) => d && d.dirtyFields && d.dirtyFields.length > 0,
      ),
    [tripDrafts],
  );

  const handleTruckInfoUpload = useCallback(
    async (fileList) => {
      const file = fileList?.[0];
      if (!file || isImportingTruck) return;

      if (!/\.(xls|xlsx|xlsm)$/i.test(file.name)) {
        setTruckStatus({
          message: 'File TRUCK INFO không đúng định dạng.',
          detail: 'Chỉ hỗ trợ .xls, .xlsx hoặc .xlsm.',
          state: 'error',
        });
        return;
      }

      setTruckStatus({
        message: 'Đang đọc file TRUCK INFO...',
        detail: file.name,
        state: 'loading',
      });
      setIsImportingTruck(true);

      try {
        const result = parseTruckInfoWorkbook(await file.arrayBuffer());
        const shipmentIndex = buildShipmentIndex(shipmentFilesRef.current);
        const matched = applyShipmentIndexToTrips(result.trips, shipmentIndex);
        const tm = templateManagerRef.current;

        // Flow 4: Pin templateFamilyId + templateVersionId per imported trip
        const tripsWithTemplates = matched.trips.map((trip) => {
          const family = tm?.matchFamilyByForwarder?.(trip.forwarder);
          return {
            ...trip,
            templateFamilyId: family?.familyId || trip.formType,
            templateVersionId: family?.activeVersionId || `${trip.formType}_v1`,
          };
        });

        setTrips(tripsWithTemplates);
        setSelectedTripId(tripsWithTemplates[0]?.id || null);
        setForwarderFilter('ALL');
        setSearchKeyword('');
        setTripDrafts({});
        setEditHistory({});

        setTruckStatus({
          message: `Đã đọc ${result.invoiceCount} INV, tạo ${result.trips.length} chuyến.`,
          detail:
            `${file.name} · Sheet: ${result.sheetName}` +
            (shipmentIndex.size > 0
              ? ` · Ghép ${matched.matchedInvoices}/${matched.totalInvoices} dòng hóa đơn`
              : ''),
          state: 'ready',
        });
        showToast?.(`Đã tạo ${result.trips.length} chuyến từ ${file.name}.`);
      } catch (error) {
        console.error('Không thể đọc file TRUCK INFO:', error);
        setTruckStatus({
          message: 'Không đọc được file TRUCK INFO.',
          detail:
            error instanceof Error
              ? error.message
              : 'Lỗi không xác định khi đọc file.',
          state: 'error',
        });
      } finally {
        setIsImportingTruck(false);
      }
    },
    [isImportingTruck, showToast],
  );

  const parseAndApplyShipmentFiles = useCallback(
    async (entries, nextConfig) => {
      setIsImportingShipment(true);
      const targetIds = new Set(entries.map((e) => e.id));
      const nextList = shipmentFilesRef.current.map((existing) =>
        targetIds.has(existing.id)
          ? {
              ...existing,
              state: 'loading',
              status: 'Đang đọc...',
              rows: 0,
              items: [],
            }
          : existing,
      );
      entries.forEach((entry) => {
        if (!nextList.some((e) => e.id === entry.id)) {
          nextList.push({
            ...entry,
            state: 'loading',
            status: 'Đang đọc...',
            rows: 0,
            items: [],
          });
        }
      });
      shipmentFilesRef.current = nextList;
      setShipmentFiles([...nextList]);

      const applyIndexLive = () => {
        const shipmentIndex = buildShipmentIndex(shipmentFilesRef.current);
        const {
          trips: matchedTrips,
          matchedInvoices,
          totalInvoices,
        } = applyShipmentIndexToTrips(tripsRef.current, shipmentIndex);
        setTrips(matchedTrips);
        return {matchedInvoices, totalInvoices};
      };

      let lastStats = {matchedInvoices: 0, totalInvoices: 0};
      const tasks = entries.map(async (entry) => {
        let updatedEntry;
        try {
          if (!entry.arrayBuffer) {
            throw new Error('Không có dữ liệu file trong bộ nhớ.');
          }
          const result = await parseShipmentWorkbookAsync(
            entry.arrayBuffer,
            nextConfig,
          );
          const notes = [];
          if (result.missingDnRows > 0)
            notes.push(`${result.missingDnRows} dòng thiếu DN`);
          if (result.missingDateRows > 0)
            notes.push(`${result.missingDateRows} dòng thiếu ngày`);
          updatedEntry = {
            ...entry,
            state: 'done',
            rows: result.matchedRows,
            items: result.items,
            status:
              `${result.uniquePairs} cặp DN/GPN · Sheet: ${result.sheetName}` +
              (notes.length > 0 ? ` (${notes.join(', ')})` : ''),
          };
        } catch (error) {
          updatedEntry = {
            ...entry,
            state: 'error',
            rows: 0,
            items: [],
            status: `Lỗi: ${error instanceof Error ? error.message : 'Không đọc được file.'}`,
          };
        }

        const current = shipmentFilesRef.current.map((item) =>
          item.id === entry.id ? updatedEntry : item,
        );
        shipmentFilesRef.current = current;
        setShipmentFiles([...current]);
        lastStats = applyIndexLive();
      });

      await Promise.all(tasks);

      const stillLoading = shipmentFilesRef.current.some(
        (f) => f.state === 'loading',
      );
      setIsImportingShipment(stillLoading);

      if (!stillLoading) {
        if (lastStats.totalInvoices > 0) {
          showToast?.(
            `Đã cập nhật Shipment: ghép ${lastStats.matchedInvoices}/${lastStats.totalInvoices} dòng hóa đơn.`,
          );
        } else {
          showToast?.(
            `Đã đọc xong ${shipmentFilesRef.current.length} file Shipment.`,
          );
        }
      }
    },
    [showToast],
  );

  const handleShipmentFilesUpload = useCallback(
    async (fileList) => {
      if (!fileList || fileList.length === 0) return;
      const incoming = Array.from(fileList);
      const batchId = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
      // Show file placeholders immediately so user sees loading feedback on the very first frame
      const placeholders = incoming.map((file, idx) => ({
        id: `${file.name}-${batchId}-${idx}`,
        name: file.name,
        ext: (file.name.split('.').pop() || 'XLSX').toUpperCase(),
        arrayBuffer: null,
        state: 'loading',
        status: 'Đang đọc...',
        rows: 0,
        items: [],
      }));
      shipmentFilesRef.current = [...shipmentFilesRef.current, ...placeholders];
      setShipmentFiles([...shipmentFilesRef.current]);
      setIsImportingShipment(true);

      const readyEntries = await Promise.all(
        incoming.map(async (file, idx) => {
          const arrayBuffer = await file.arrayBuffer();
          return {...placeholders[idx], arrayBuffer};
        }),
      );
      await parseAndApplyShipmentFiles(readyEntries, columnConfig);
    },
    [columnConfig, parseAndApplyShipmentFiles],
  );

  const saveShipmentColumnConfig = useCallback(
    async (rawConfig) => {
      if (isImportingShipment) {
        showToast?.(
          'Đang đọc file Shipment. Hãy lưu cấu hình sau khi hoàn tất.',
        );
        return false;
      }
      let nextConfig;
      try {
        nextConfig = validateColumnConfig(rawConfig);
      } catch (error) {
        showToast?.(
          error instanceof Error
            ? error.message
            : 'Tên cột cấu hình không hợp lệ.',
        );
        return false;
      }
      try {
        window.localStorage.setItem(
          STORAGE_KEYS.SHIPMENT_COLUMN_CONFIG,
          JSON.stringify(nextConfig),
        );
      } catch {
        showToast?.('Không thể lưu cấu hình vào trình duyệt.');
        return false;
      }
      setColumnConfig(nextConfig);
      if (shipmentFilesRef.current.length > 0) {
        await parseAndApplyShipmentFiles(shipmentFilesRef.current, nextConfig);
      } else {
        showToast?.('Đã lưu cấu hình cột Shipment.');
      }
      return true;
    },
    [isImportingShipment, parseAndApplyShipmentFiles, showToast],
  );

  const resetShipmentColumnConfig = useCallback(
    () => saveShipmentColumnConfig(DEFAULT_SHIPMENT_COLUMN_CONFIG),
    [saveShipmentColumnConfig],
  );

  const applyRemoteColumnConfig = useCallback(
    (rawConfig) => {
      try {
        const nextConfig = validateColumnConfig(rawConfig);
        window.localStorage.setItem(
          STORAGE_KEYS.SHIPMENT_COLUMN_CONFIG,
          JSON.stringify(nextConfig),
        );
        setColumnConfig(nextConfig);
        return true;
      } catch {
        return false;
      }
    },
    [],
  );

  const savePageSetup = useCallback(
    (rawSetup) => {
      const next = normalizePageSetup(rawSetup);
      try {
        window.localStorage.setItem(
          STORAGE_KEYS.PRINT_PAGE_SETUP,
          JSON.stringify(next),
        );
      } catch {
        showToast?.('Không thể lưu cài đặt trang in vào trình duyệt.');
        return false;
      }
      setPageSetup(next);
      showToast?.('Đã lưu cài đặt trang in (áp dụng cho cả Web & Excel).');
      return true;
    },
    [showToast],
  );

  const resetPageSetup = useCallback(
    () => savePageSetup(DEFAULT_PAGE_SETUP),
    [savePageSetup],
  );

  const updateTemplateStatus = useCallback(
    (id, fileName) => {
      setTemplates((prev) =>
        prev.map((t) =>
          t.id === id
            ? {
                ...t,
                status: `Đã chọn ${fileName} (chưa áp dụng vào biên bản)`,
              }
            : t,
        ),
      );
      showToast?.('File mẫu chưa được lưu hoặc sử dụng để tạo biên bản.');
    },
    [showToast],
  );

  const getTripDetailsValues = useCallback(
    (trip) => ({
      date: dateToInputValue(trip?.dateStr || ''),
      time: trip?.timeStr || '',
      plate: trip?.plate || '',
      seal: trip?.seal || '',
      driver: trip?.driver || '',
      phone: trip?.phone || '',
      driverId: trip?.driverId || '',
    }),
    [],
  );

  const stageTripDetail = useCallback(
    (tripId, field, value) => {
      const target = trips.find((t) => t.id === tripId);
      if (!target) return;
      setTripDrafts((prev) => {
        const existing = prev[tripId] || {
          values: getTripDetailsValues(target),
          dirtyFields: [],
        };
        const dirtyFields = existing.dirtyFields.includes(field)
          ? existing.dirtyFields
          : [...existing.dirtyFields, field];
        return {
          ...prev,
          [tripId]: {
            values: {...existing.values, [field]: value},
            dirtyFields,
          },
        };
      });
    },
    [getTripDetailsValues, trips],
  );

  const saveTripDetails = useCallback(
    (tripId) => {
      const draft = tripDrafts[tripId];
      if (!draft || draft.dirtyFields.length === 0) {
        showToast?.('Không có thông tin mới để lưu.');
        return;
      }
      setTrips((prev) =>
        prev.map((t) =>
          t.id === tripId
            ? {
                ...t,
                dateStr: dateFromInputValue(draft.values.date) || t.dateStr,
                timeStr: draft.values.time,
                plate: draft.values.plate,
                seal: draft.values.seal,
                driver: draft.values.driver,
                phone: draft.values.phone,
                driverId: draft.values.driverId,
              }
            : t,
        ),
      );
      setTripDrafts((prev) => {
        const next = {...prev};
        delete next[tripId];
        return next;
      });
      showToast?.('Đã lưu thông tin chuyến.');
    },
    [showToast, tripDrafts],
  );

  const updateTripField = useCallback((tripId, field, value) => {
    if (!tripId || !field) return;
    setTrips((prev) =>
      prev.map((t) => (t.id === tripId ? {...t, [field]: value} : t)),
    );
    setTripDrafts((prev) => {
      const existing = prev[tripId];
      if (!existing) return prev;
      return {
        ...prev,
        [tripId]: {
          ...existing,
          values: {...existing.values, [field]: value},
        },
      };
    });
  }, []);

  const recordTripFieldHistory = useCallback((tripId, field, before, after) => {
    if (!tripId || !field || before === after) return;
    setEditHistory((h) => ({
      ...h,
      [tripId]: [
        ...(h[tripId] || []),
        {type: 'tripField', field, before, after},
      ],
    }));
  }, []);

  const setTripTemplateVersion = useCallback(
    (tripId, versionId) => {
      if (!tripId || !versionId) return;
      setTrips((prev) =>
        prev.map((t) =>
          t.id === tripId ? {...t, templateVersionId: versionId} : t,
        ),
      );
      showToast?.('Đã đổi phiên bản mẫu cho riêng chuyến này.');
    },
    [showToast],
  );

  const saveDefaultSignature = useCallback(
    (signature, applyToLoadedTrips = true) => {
      try {
        if (signature) {
          window.localStorage.setItem(
            STORAGE_KEYS.DEFAULT_WAREHOUSE_SIGNATURE,
            JSON.stringify(signature),
          );
        } else {
          window.localStorage.removeItem(
            STORAGE_KEYS.DEFAULT_WAREHOUSE_SIGNATURE,
          );
        }
      } catch {
        showToast?.('Không thể lưu chữ ký mặc định vào trình duyệt.');
        return false;
      }
      setDefaultSignature(signature || null);
      if (applyToLoadedTrips) {
        setTrips((prev) =>
          prev.map((t) => ({
            ...t,
            warehouseSignatureData: '',
            warehouseSigner: '',
            warehouseSignerStyle: '',
            warehouseSignatureSourceText: '',
            warehouseSignatureHidden: false,
          })),
        );
      }
      showToast?.(
        signature
          ? 'Đã cập nhật chữ ký mặc định cho các biên bản.'
          : 'Đã xóa chữ ký mặc định.',
      );
      return true;
    },
    [showToast],
  );

  const saveWarehouseSignature = useCallback(
    (tripId, signature, setAsDefault = false) => {
      if (setAsDefault) {
        saveDefaultSignature(signature, true);
        return;
      }
      setTrips((prev) =>
        prev.map((t) => {
          if (t.id !== tripId) return t;
          if (!signature) {
            return {
              ...t,
              warehouseSignatureData: '',
              warehouseSigner: '',
              warehouseSignerStyle: '',
              warehouseSignatureSourceText: '',
              warehouseSignatureHidden: true,
            };
          }
          if (signature.mode === 'text') {
            return {
              ...t,
              warehouseSignatureData: '',
              warehouseSigner: signature.text || '',
              warehouseSignerStyle: signature.textStyle || 'plain',
              warehouseSignatureSourceText: '',
              warehouseSignatureHidden: false,
            };
          }
          return {
            ...t,
            warehouseSignatureData: signature.dataUrl || '',
            warehouseSigner: '',
            warehouseSignerStyle: signature.textStyle || '',
            warehouseSignatureSourceText: signature.sourceText || '',
            warehouseSignatureHidden: false,
          };
        }),
      );
      showToast?.(
        signature
          ? 'Đã lưu chữ ký kho cho chuyến này.'
          : 'Đã xóa chữ ký kho cho chuyến này.',
      );
    },
    [saveDefaultSignature, showToast],
  );

  const applyCellFormatting = useCallback(
    (tripId, formatKeys, property, value) => {
      if (!tripId || !formatKeys.length) return;
      setTrips((prev) =>
        prev.map((t) => {
          if (t.id !== tripId) return t;
          const formatting = {...(t.operationFormatting || {})};
          const changes = [];
          formatKeys.forEach((key) => {
            const before = formatting[key] ? {...formatting[key]} : undefined;
            const next = {...(formatting[key] || {})};
            if (value === '' || value === undefined || value === null) {
              delete next[property];
            } else {
              next[property] = value;
            }
            if (Object.keys(next).length > 0) formatting[key] = next;
            else delete formatting[key];
            changes.push({
              key,
              before,
              after: formatting[key] ? {...formatting[key]} : undefined,
            });
          });
          setEditHistory((h) => ({
            ...h,
            [tripId]: [...(h[tripId] || []), {type: 'format', changes}],
          }));
          return {...t, operationFormatting: formatting};
        }),
      );
    },
    [],
  );

  const updateCellContent = useCallback(
    (tripId, formatKey, htmlContent, beforeContent) => {
      if (!tripId || !formatKey) return;
      setTrips((prev) =>
        prev.map((t) => {
          if (t.id !== tripId) return t;
          const contents = {...(t.operationCellContents || {})};
          contents[formatKey] = htmlContent;
          setEditHistory((h) => ({
            ...h,
            [tripId]: [
              ...(h[tripId] || []),
              {
                type: 'content',
                key: formatKey,
                before: beforeContent,
                after: htmlContent,
              },
            ],
          }));
          return {...t, operationCellContents: contents};
        }),
      );
    },
    [],
  );

  const undoLastOperationEdit = useCallback(
    (tripId) => {
      const stack = editHistory[tripId] || [];
      if (stack.length === 0) return false;
      const last = stack[stack.length - 1];
      setEditHistory((prev) => ({
        ...prev,
        [tripId]: stack.slice(0, -1),
      }));
      setTrips((prev) =>
        prev.map((t) => {
          if (t.id !== tripId) return t;
          if (last.type === 'format') {
            const formatting = {...(t.operationFormatting || {})};
            last.changes.forEach(({key, before}) => {
              if (before) formatting[key] = {...before};
              else delete formatting[key];
            });
            return {...t, operationFormatting: formatting};
          }
          if (last.type === 'content') {
            const contents = {...(t.operationCellContents || {})};
            if (last.before === undefined) delete contents[last.key];
            else contents[last.key] = last.before;
            return {...t, operationCellContents: contents};
          }
          if (last.type === 'tripField') {
            return {...t, [last.field]: last.before};
          }
          return t;
        }),
      );
      showToast?.('Đã hoàn tác thay đổi gần nhất.');
      return true;
    },
    [editHistory, showToast],
  );

  return {
    templates,
    trips,
    filteredTrips,
    selectedTripId,
    setSelectedTripId,
    activeTrip,
    previewTrip,
    shipmentFiles,
    columnConfig,
    pageSetup,
    defaultSignature,
    forwarderFilter,
    setForwarderFilter,
    searchKeyword,
    setSearchKeyword,
    truckStatus,
    isImportingTruck,
    isImportingShipment,
    modelTotals,
    dashboardStats,
    tripDrafts,
    hasUnsavedDrafts,
    handleTruckInfoUpload,
    handleShipmentFilesUpload,
    saveShipmentColumnConfig,
    resetShipmentColumnConfig,
    applyRemoteColumnConfig,
    savePageSetup,
    resetPageSetup,
    updateTemplateStatus,
    getTripDetailsValues,
    stageTripDetail,
    saveTripDetails,
    updateTripField,
    recordTripFieldHistory,
    setTripTemplateVersion,
    saveDefaultSignature,
    saveWarehouseSignature,
    applyCellFormatting,
    updateCellContent,
    undoLastOperationEdit,
  };
}
