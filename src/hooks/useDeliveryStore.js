import {useCallback, useMemo, useRef, useState} from 'react';
import {INITIAL_TEMPLATES} from '../constants/carriers';
import {
  DEFAULT_SHIPMENT_COLUMN_CONFIG,
  STORAGE_KEYS,
} from '../constants/storageKeys';
import {parseTruckInfoWorkbook} from '../services/truckInfoImporter';
import {
  parseShipmentWorkbook,
  validateColumnConfig,
} from '../services/shipmentImporter';
import {
  applyShipmentIndexToTrips,
  buildShipmentIndex,
  computeModelTotalsForTrip,
} from '../services/shipmentMatcher';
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

export function useDeliveryStore(showToast, templateManager) {
  const [templates, setTemplates] = useState(INITIAL_TEMPLATES);
  const [trips, setTrips] = useState([]);
  const [selectedTripId, setSelectedTripId] = useState(null);
  const [shipmentFiles, setShipmentFiles] = useState([]);
  const [columnConfig, setColumnConfig] = useState(loadInitialColumnConfig);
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
      ),
    [trips, shipmentFiles, templateManager?.families, templates],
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
            templateVersionId:
              family?.activeVersionId || `${trip.formType}_v1`,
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
        showToast?.(
          `Đã tạo ${result.trips.length} chuyến từ ${file.name}.`,
        );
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
      const updated = entries.map((e) => ({
        ...e,
        status: 'Đang đọc...',
        rows: 0,
        items: [],
      }));
      setShipmentFiles([...updated]);

      for (let i = 0; i < updated.length; i += 1) {
        const entry = updated[i];
        try {
          if (!entry.arrayBuffer) {
            throw new Error('Không có dữ liệu file trong bộ nhớ.');
          }
          const result = await parseShipmentWorkbook(
            entry.arrayBuffer.slice(0),
            nextConfig,
          );
          const notes = [];
          if (result.missingDnRows > 0)
            notes.push(`${result.missingDnRows} dòng thiếu DN`);
          if (result.missingDateRows > 0)
            notes.push(`${result.missingDateRows} dòng thiếu ngày`);
          updated[i] = {
            ...entry,
            rows: result.matchedRows,
            items: result.items,
            status:
              `${result.uniquePairs} cặp DN/GPN · Sheet: ${result.sheetName}` +
              (notes.length > 0 ? ` (${notes.join(', ')})` : ''),
          };
        } catch (error) {
          updated[i] = {
            ...entry,
            rows: 0,
            items: [],
            status: `Lỗi: ${error instanceof Error ? error.message : 'Không đọc được file.'}`,
          };
        }
        setShipmentFiles([...updated]);
      }

      const shipmentIndex = buildShipmentIndex(updated);
      const {trips: matchedTrips, matchedInvoices, totalInvoices} =
        applyShipmentIndexToTrips(tripsRef.current, shipmentIndex);
      setTrips(matchedTrips);
      setIsImportingShipment(false);

      if (totalInvoices > 0) {
        showToast?.(
          `Đã cập nhật Shipment: ghép ${matchedInvoices}/${totalInvoices} dòng hóa đơn.`,
        );
      } else {
        showToast?.(`Đã đọc ${updated.length} file Shipment.`);
      }
    },
    [showToast],
  );

  const handleShipmentFilesUpload = useCallback(
    async (fileList) => {
      if (!fileList || fileList.length === 0 || isImportingShipment) return;
      const incoming = Array.from(fileList);
      const entries = [];
      for (const file of incoming) {
        const ext = (file.name.split('.').pop() || 'XLSX').toUpperCase();
        const arrayBuffer = await file.arrayBuffer();
        entries.push({
          id: `${file.name}-${Date.now()}-${Math.random()}`,
          name: file.name,
          ext,
          arrayBuffer,
          status: 'Đang đọc...',
          rows: 0,
          items: [],
        });
      }
      const merged = [...shipmentFilesRef.current, ...entries];
      await parseAndApplyShipmentFiles(merged, columnConfig);
    },
    [columnConfig, isImportingShipment, parseAndApplyShipmentFiles],
  );

  const saveShipmentColumnConfig = useCallback(
    async (rawConfig) => {
      if (isImportingShipment) {
        showToast?.('Đang đọc file Shipment. Hãy lưu cấu hình sau khi hoàn tất.');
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

  const saveWarehouseSignature = useCallback(
    (tripId, dataUrl) => {
      setTrips((prev) =>
        prev.map((t) =>
          t.id === tripId ? {...t, warehouseSignatureData: dataUrl} : t,
        ),
      );
      showToast?.('Đã lưu chữ ký kho cho chuyến này.');
    },
    [showToast],
  );

  const applyCellFormatting = useCallback((tripId, formatKeys, property, value) => {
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
          changes.push({key, before, after: formatting[key] ? {...formatting[key]} : undefined});
        });
        setEditHistory((h) => ({
          ...h,
          [tripId]: [...(h[tripId] || []), {type: 'format', changes}],
        }));
        return {...t, operationFormatting: formatting};
      }),
    );
  }, []);

  const updateCellContent = useCallback((tripId, formatKey, htmlContent, beforeContent) => {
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
            {type: 'content', key: formatKey, before: beforeContent, after: htmlContent},
          ],
        }));
        return {...t, operationCellContents: contents};
      }),
    );
  }, []);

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
    updateTemplateStatus,
    getTripDetailsValues,
    stageTripDetail,
    saveTripDetails,
    setTripTemplateVersion,
    saveWarehouseSignature,
    applyCellFormatting,
    updateCellContent,
    undoLastOperationEdit,
  };
}
