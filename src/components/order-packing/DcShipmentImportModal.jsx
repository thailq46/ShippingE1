import {
  AlertTriangle,
  Calendar,
  CheckCircle2,
  Database,
  FileSpreadsheet,
  Info,
  Layers,
  Loader2,
  RotateCcw,
  Save,
  SlidersHorizontal,
  Upload,
  X,
} from 'lucide-react';
import {useEffect, useMemo, useRef, useState} from 'react';
import {
  buildA1Map,
  computePlanShipRow,
  DEFAULT_COLUMN_MAPPING,
  formatDisplayDate,
  getExcelWeekNum,
  getNextWeekRange,
  getPrimaryAliasLabel,
  MAPPING_FIELDS,
  normalizeColumnLetter,
  normalizeColumnMapping,
  parseDcShipmentFile,
  splitQtyIntoPallets,
} from '../../services/orderPacking';
import {Modal} from '../common/Modal';
import {Select} from '../common/Select';

const fmtNum = (n) => Number(n || 0).toLocaleString('en-US');

const DAY_LABELS = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
function getDayLabel(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return DAY_LABELS[d.getDay()] || '';
}

function getTodayIso() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function DcShipmentImportModal({
  open,
  onClose,
  a1Rows,
  existingPlanRows,
  isLiveDb,
  isAppending,
  columnMapping,
  columnMappingMeta,
  isSavingMapping,
  onSaveColumnMapping,
  onCommit,
  showToast,
}) {
  const fileRef = useRef(null);
  const rawFilesRef = useRef([]); // lưu mảng { name, buffer } để re-parse khi đổi mapping
  const workerRef = useRef(null);
  const workerDisabledRef = useRef(false);
  const workerSeqRef = useRef(1);
  const pendingWorkerRef = useRef(new Map());
  const [parsing, setParsing] = useState(false);
  const [parseProgress, setParseProgress] = useState(null); // { current, total, fileName }
  const [loadedFiles, setLoadedFiles] = useState([]); // array of parseDcShipmentFile results
  const [selectedDates, setSelectedDates] = useState([]);
  const [showPastDates, setShowPastDates] = useState(false);
  const [skipDuplicates, setSkipDuplicates] = useState(true);
  const [skipMissingDn, setSkipMissingDn] = useState(false);
  const [openHelpKey, setOpenHelpKey] = useState(null); // 'dup' | 'missingDn' | null
  const [dragOver, setDragOver] = useState(false);

  const activeMapping = useMemo(
    () => normalizeColumnMapping(columnMapping || DEFAULT_COLUMN_MAPPING),
    [columnMapping],
  );
  const [mappingOpen, setMappingOpen] = useState(false);
  const [draftMapping, setDraftMapping] = useState(() => activeMapping);

  useEffect(() => {
    setDraftMapping(activeMapping);
  }, [activeMapping]);

  useEffect(() => {
    const pending = pendingWorkerRef.current;
    return () => {
      if (workerRef.current) {
        workerRef.current.terminate();
        workerRef.current = null;
      }
      pending.forEach((p) => p.reject(new Error('Đã đóng hộp thoại import.')));
      pending.clear();
    };
  }, []);

  const parseOneFileAsync = async (entry, mappingToUse) => {
    if (!workerDisabledRef.current && typeof Worker !== 'undefined') {
      try {
        if (!workerRef.current) {
          const w = new Worker(
            new URL('../../workers/dcShipmentParser.worker.js', import.meta.url),
            { type: 'module' },
          );
          w.onmessage = (event) => {
            const { id, ok, result, error } = event.data || {};
            const slot = pendingWorkerRef.current.get(id);
            if (!slot) return;
            pendingWorkerRef.current.delete(id);
            if (ok) slot.resolve(result);
            else slot.reject(new Error(error || 'Không đọc được file Shipment DC.'));
          };
          w.onerror = () => {
            workerDisabledRef.current = true;
            pendingWorkerRef.current.forEach((p) => {
              const err = new Error('Worker đọc file Excel gặp lỗi.');
              err.code = 'WORKER_UNAVAILABLE';
              p.reject(err);
            });
            pendingWorkerRef.current.clear();
            w.terminate();
            workerRef.current = null;
          };
          workerRef.current = w;
        }

        const id = workerSeqRef.current++;
        // Clone để transfer zero-copy sang worker mà vẫn giữ nguyên buffer gốc trong rawFilesRef khi re-parse
        const transferableBuffer = entry.buffer.slice(0);
        return await new Promise((resolve, reject) => {
          pendingWorkerRef.current.set(id, { resolve, reject });
          workerRef.current.postMessage(
            {
              id,
              arrayBuffer: transferableBuffer,
              fileName: entry.name,
              columnMapping: mappingToUse,
            },
            [transferableBuffer],
          );
        });
      } catch (err) {
        if (err?.code === 'WORKER_UNAVAILABLE' || !workerRef.current) {
          workerDisabledRef.current = true;
          await new Promise((resolve) => setTimeout(resolve, 0));
          return parseDcShipmentFile(entry.buffer, entry.name, mappingToUse);
        }
        throw err;
      }
    }

    await new Promise((resolve) => setTimeout(resolve, 0));
    return parseDcShipmentFile(entry.buffer, entry.name, mappingToUse);
  };

  const todayIso = useMemo(() => getTodayIso(), []);
  const nextWeek = useMemo(() => getNextWeekRange(new Date()), []);
  const a1Map = useMemo(() => buildA1Map(a1Rows), [a1Rows]);

  const existingDnSet = useMemo(() => {
    const set = new Set();
    for (const r of existingPlanRows || []) {
      const dn = String(r.dn || '').trim();
      if (dn) set.add(dn);
    }
    return set;
  }, [existingPlanRows]);

  // Hợp nhất dữ liệu từ nhiều file DC Shipment
  const allRows = useMemo(
    () => loadedFiles.flatMap((f) => f.rows || []),
    [loadedFiles],
  );

  const dateSummaries = useMemo(() => {
    const map = new Map();
    for (const r of allRows) {
      if (!r.shipDate) continue;
      if (!map.has(r.shipDate)) {
        map.set(r.shipDate, {
          date: r.shipDate,
          week: getExcelWeekNum(r.shipDate),
          dayLabel: getDayLabel(r.shipDate),
          rowCount: 0,
          totalQty: 0,
          missingDnCount: 0,
          isPast: r.shipDate < todayIso,
          isToday: r.shipDate === todayIso,
          isNextWeek:
            r.shipDate >= nextWeek.start && r.shipDate <= nextWeek.end,
        });
      }
      const s = map.get(r.shipDate);
      s.rowCount += 1;
      s.totalQty += Number(r.qty) || 0;
      if (!r.dn) s.missingDnCount += 1;
    }
    return [...map.values()].sort((a, b) => a.date.localeCompare(b.date));
  }, [allRows, nextWeek, todayIso]);

  const upcomingDateSummaries = useMemo(
    () => dateSummaries.filter((d) => !d.isPast),
    [dateSummaries],
  );
  const pastDateCount = dateSummaries.length - upcomingDateSummaries.length;
  const visibleDateSummaries = showPastDates
    ? dateSummaries
    : upcomingDateSummaries;
  const hasToday = useMemo(
    () => dateSummaries.some((d) => d.isToday),
    [dateSummaries],
  );

  const runParseBuffers = async (entries, mappingToUse) => {
    const results = [];
    for (let i = 0; i < entries.length; i += 1) {
      const entry = entries[i];
      setParseProgress({
        current: i + 1,
        total: entries.length,
        fileName: entry.name,
      });
      const parsed = await parseOneFileAsync(entry, mappingToUse);
      results.push(parsed);
    }
    setLoadedFiles(results);

    const allDates = [
      ...new Set(
        results
          .flatMap((f) => f.dateSummaries.map((d) => d.date))
          .filter(Boolean),
      ),
    ].sort();
    const todayOrAfter = allDates.filter((d) => d >= todayIso);
    const afterToday = allDates.filter((d) => d > todayIso);
    const nwAfterToday = afterToday.filter(
      (d) => d >= nextWeek.start && d <= nextWeek.end,
    );

    if (todayOrAfter.includes(todayIso)) {
      setShowPastDates(false);
      setSelectedDates([todayIso]);
    } else if (nwAfterToday.length > 0) {
      setShowPastDates(false);
      setSelectedDates(nwAfterToday);
    } else if (afterToday.length > 0) {
      setShowPastDates(false);
      setSelectedDates(afterToday);
    } else {
      setShowPastDates(true);
      setSelectedDates(allDates.slice(-4));
    }
  };

  const parseFiles = async (fileList) => {
    const files = [...(fileList || [])];
    if (!files.length || parsing) return;
    setParsing(true);
    setParseProgress({
      current: 1,
      total: files.length,
      fileName: files[0].name,
    });
    try {
      const entries = [];
      for (const file of files) {
        const buffer = await file.arrayBuffer();
        entries.push({name: file.name, buffer});
      }
      rawFilesRef.current = entries;
      await runParseBuffers(entries, activeMapping);
    } catch (err) {
      console.error('DC Shipment parse error:', err);
      showToast?.(`Lỗi đọc file Shipment DC: ${err?.message || err}`);
    } finally {
      setParsing(false);
      setParseProgress(null);
    }
  };

  const detectedHeadersFromFirstFile = useMemo(
    () => loadedFiles[0]?.detectedHeaders || [],
    [loadedFiles],
  );

  const planColsSummaryText = useMemo(
    () => MAPPING_FIELDS.map((f) => activeMapping.planDest[f.key]).join(', '),
    [activeMapping],
  );

  const updateDraftDcSource = (key, value) => {
    setDraftMapping((prev) => ({
      ...prev,
      dcSource: {...prev.dcSource, [key]: value},
    }));
  };

  const updateDraftPlanDest = (key, value) => {
    setDraftMapping((prev) => ({
      ...prev,
      planDest: {
        ...prev.planDest,
        [key]:
          key === 'minDataRow'
            ? value
            : String(value || '')
                .toUpperCase()
                .replace(/[^A-Z]/g, '')
                .slice(0, 3),
      },
    }));
  };

  const updateDraftPkDest = (key, value) => {
    setDraftMapping((prev) => ({
      ...prev,
      pkDest: {
        ...prev.pkDest,
        [key]:
          key === 'dn' || key === 'palletQty'
            ? String(value || '')
                .toUpperCase()
                .replace(/[^A-Z]/g, '')
                .slice(0, 3)
            : value,
      },
    }));
  };

  const appendHeaderToDraft = (fieldKey, headerLabel) => {
    if (!headerLabel) return;
    setDraftMapping((prev) => {
      const cur = String(prev.dcSource[fieldKey] || '').trim();
      const parts = cur
        ? cur
            .split(/[,;|\n]/)
            .map((s) => s.trim())
            .filter(Boolean)
        : [];
      const exists = parts.some(
        (p) => p.toLowerCase() === headerLabel.toLowerCase(),
      );
      const next = exists ? cur : [headerLabel, ...parts].join(', ');
      return {
        ...prev,
        dcSource: {...prev.dcSource, [fieldKey]: next},
      };
    });
  };

  const handleSaveMapping = async () => {
    for (const f of MAPPING_FIELDS) {
      if (f.required && !normalizeColumnLetter(draftMapping.planDest[f.key])) {
        showToast?.(`Cột đích Plan ship của "${f.label}" không hợp lệ (cần A..ZZZ).`);
        return;
      }
      if (f.required && !String(draftMapping.dcSource[f.key] || '').trim()) {
        showToast?.(`Tên cột nguồn DC của "${f.label}" không được để trống.`);
        return;
      }
    }
    if (
      !normalizeColumnLetter(draftMapping.pkDest.dn) ||
      !normalizeColumnLetter(draftMapping.pkDest.palletQty)
    ) {
      showToast?.('Cột DN và SL Pallet của Check sheet PK phải là chữ cái cột hợp lệ (VD: H, O).');
      return;
    }

    try {
      const saved = onSaveColumnMapping
        ? await onSaveColumnMapping(draftMapping, {
            saveToGoogleSheets: isLiveDb,
          })
        : normalizeColumnMapping(draftMapping);
      setMappingOpen(false);
      if (rawFilesRef.current.length > 0) {
        setParsing(true);
        try {
          await runParseBuffers(rawFilesRef.current, saved);
        } catch (err) {
          showToast?.(`Đã lưu mapping, nhưng đọc lại file DC lỗi: ${err?.message || err}`);
        } finally {
          setParsing(false);
          setParseProgress(null);
        }
      }
    } catch {
      // toast đã được xử lý trong store
    }
  };

  const toggleDate = (date) => {
    setSelectedDates((prev) =>
      prev.includes(date)
        ? prev.filter((d) => d !== date)
        : [...prev, date].sort(),
    );
  };

  const selectToday = () => {
    if (hasToday) {
      setSelectedDates([todayIso]);
    } else {
      showToast?.(
        `Không có shipment cho ngày hôm nay (${formatDisplayDate(todayIso)}).`,
      );
    }
  };

  const selectNextWeek = () => {
    const nw = dateSummaries
      .filter((d) => d.isNextWeek && !d.isPast)
      .map((d) => d.date);
    setSelectedDates(nw);
    if (!nw.length) {
      showToast?.(
        `Không có ngày nào trong tuần sau (${formatDisplayDate(nextWeek.start)}–${formatDisplayDate(nextWeek.end)}).`,
      );
    }
  };

  // Lọc & tính trước kế hoạch + tách pallet
  const preview = useMemo(() => {
    const dateSet = new Set(selectedDates);
    const seenBatchDn = new Set();
    const items = [];
    const toAppend = [];
    let dupCount = 0;
    let missingDnCount = 0;
    let missingMasterCount = 0;
    let totalPallets = 0;
    let fullPallets = 0;
    let nonFullPallets = 0;

    for (const raw of allRows) {
      if (!dateSet.has(raw.shipDate)) continue;
      const computed = computePlanShipRow(raw, a1Map);
      const isDupExisting = Boolean(raw.dn && existingDnSet.has(raw.dn));
      const isDupInBatch = Boolean(raw.dn && seenBatchDn.has(raw.dn));
      const isDup = isDupExisting || isDupInBatch;
      const isMissingDn = !raw.dn;

      if (isDup) dupCount += 1;
      if (isMissingDn) missingDnCount += 1;

      const excluded =
        (skipDuplicates && isDup) || (skipMissingDn && isMissingDn);
      const parts = splitQtyIntoPallets(computed.qty, computed.qtyPerFullPL);

      if (!excluded) {
        if (raw.dn) seenBatchDn.add(raw.dn);
        if (computed.missingMaster) missingMasterCount += 1;
        totalPallets += parts.length;
        fullPallets += parts.filter((p) => p.isFull).length;
        nonFullPallets += parts.filter((p) => !p.isFull).length;
        toAppend.push({raw, computed, parts});
      }

      items.push({
        raw,
        computed,
        parts,
        isDupExisting,
        isDupInBatch,
        isMissingDn,
        excluded,
      });
    }

    const totalQty = toAppend.reduce(
      (s, x) => s + (Number(x.computed.qty) || 0),
      0,
    );

    return {
      items,
      toAppend,
      totalQty,
      dupCount,
      missingDnCount,
      missingMasterCount,
      totalPallets,
      fullPallets,
      nonFullPallets,
    };
  }, [
    allRows,
    selectedDates,
    a1Map,
    existingDnSet,
    skipDuplicates,
    skipMissingDn,
  ]);

  const handleClose = () => {
    if (isAppending) return;
    onClose?.();
  };

  const handleConfirm = async (writeToGoogleSheets) => {
    if (!preview.toAppend.length) {
      showToast?.('Không có dòng dữ liệu nào được chọn để ghi.');
      return;
    }
    const planRows = preview.toAppend.map((x) => ({
      shipDate: x.raw.shipDate,
      sku: x.raw.sku,
      qty: x.raw.qty,
      dn: x.raw.dn,
      remark: x.raw.remark,
      country: x.raw.country,
      forwarder: x.raw.forwarder,
      ncuCu: x.raw.ncuCu,
    }));

    const ok = await onCommit({planRows, writeToGoogleSheets});
    if (ok) {
      onClose?.();
    }
  };

  return (
    <Modal
      id="op-dc-import-modal"
      open={open}
      title="Làm Order Packing từ file Shipment DC"
      boxClassName="op-dc-modal-box"
      onClose={handleClose}
      footer={
        <>
          <button
            type="button"
            className="btn"
            disabled={isAppending}
            onClick={handleClose}
          >
            Hủy
          </button>

          <button
            type="button"
            className="btn btn-primary"
            disabled={isAppending || preview.toAppend.length === 0}
            onClick={() => handleConfirm(isLiveDb)}
          >
            {isAppending ? (
              <Loader2 size={14} className="op-spin" />
            ) : (
              <Layers size={14} />
            )}
            {isLiveDb
              ? `Ghi tiếp ${preview.toAppend.length} DN (${preview.totalPallets} PL) vào Google Sheets`
              : `Nối ${preview.toAppend.length} DN (${preview.totalPallets} PL) vào Plan ship`}
          </button>
        </>
      }
    >
      <input
        ref={fileRef}
        type="file"
        accept=".xlsm,.xlsx,.xls"
        multiple
        style={{display: 'none'}}
        onChange={(e) => {
          parseFiles(e.target.files);
          e.target.value = '';
        }}
      />

      {/* Dynamic Mapping Banner + Editor */}
      <div className="op-dc-mapping-note">
        <div className="op-dc-mapping-head">
          <div className="op-dc-mapping-summary">
            <strong>Mapping cột (Plan ship ← DC):</strong>{' '}
            {MAPPING_FIELDS.map((field, idx) => {
              const matchedCol = loadedFiles[0]?.mappedColumns?.[field.key];
              const matchedHeader = loadedFiles[0]?.mappedHeaders?.[field.key];
              const srcLabel =
                matchedHeader ||
                getPrimaryAliasLabel(activeMapping.dcSource[field.key]) ||
                field.defaultHint;
              return (
                <span key={field.key}>
                  {idx > 0 ? ' · ' : ''}
                  <code>
                    {field.label} ({activeMapping.planDest[field.key]}) ←{' '}
                    {srcLabel}
                    {matchedCol ? ` [${matchedCol}]` : ''}
                  </code>
                </span>
              );
            })}
          </div>
          <div className="op-dc-mapping-actions">
            <span
              className={`op-dc-source-pill${columnMappingMeta?.source === 'sheet' ? ' is-db' : ''}`}
              title={
                columnMappingMeta?.updatedAt
                  ? `Cập nhật lúc: ${columnMappingMeta.updatedAt}`
                  : 'Đang dùng cấu hình mặc định'
              }
            >
              <Database size={11} />
              {columnMappingMeta?.source === 'sheet'
                ? `DB: ${columnMappingMeta?.sheetName || '_AppConfig'}`
                : columnMappingMeta?.source === 'local'
                  ? 'Lưu Local'
                  : 'Mặc định'}
            </span>
            <button
              type="button"
              className="btn btn-sm op-dc-map-toggle-btn"
              onClick={() => {
                if (!mappingOpen) setDraftMapping(activeMapping);
                setMappingOpen((v) => !v);
              }}
            >
              <SlidersHorizontal size={12} />
              {mappingOpen ? 'Đóng cấu hình' : 'Tùy chỉnh cột'}
            </button>
          </div>
        </div>

        {mappingOpen && (
          <div className="op-dc-mapping-editor">
            <div className="op-dc-mapping-editor-desc">
              Nhập các tên cột khả dĩ trong file DC (cách nhau bởi dấu phẩy{' '}
              <code>,</code>) và chữ cái cột đích trên Google Sheets. Cấu hình
              được lưu trực tiếp vào tab{' '}
              <code>{columnMappingMeta?.sheetName || '_AppConfig'}</code> trên
              Google Sheets để cả nhóm dùng chung.
            </div>

            <div className="op-dc-map-table-wrap">
              <table className="op-dc-map-table">
                <thead>
                  <tr>
                    <th style={{width: 120}}>Trường dữ liệu</th>
                    <th>Tên cột trong file DC (nhiều alias cách nhau bằng ,)</th>
                    {detectedHeadersFromFirstFile.length > 0 && (
                      <th style={{width: 185}}>Chọn nhanh từ file DC</th>
                    )}
                    <th style={{width: 96, textAlign: 'center'}}>
                      Cột Plan ship
                    </th>
                    {loadedFiles.length > 0 && (
                      <th style={{width: 118, textAlign: 'center'}}>
                        Trạng thái
                      </th>
                    )}
                  </tr>
                </thead>
                <tbody>
                  {MAPPING_FIELDS.map((field) => {
                    const matchedCol =
                      loadedFiles[0]?.mappedColumns?.[field.key];
                    const matchedHeader =
                      loadedFiles[0]?.mappedHeaders?.[field.key];
                    const existingAliasSet = new Set(
                      String(draftMapping.dcSource[field.key] || '')
                        .split(/[,;|\n]/)
                        .map((s) => s.trim().toLowerCase())
                        .filter(Boolean),
                    );
                    const quickPickOptions = detectedHeadersFromFirstFile.map(
                      (h) => {
                        const isAdded = existingAliasSet.has(
                          h.label.toLowerCase(),
                        );
                        return {
                          value: `${h.col}::${h.label}`,
                          code: h.col,
                          text: h.label,
                          label: `${h.col} — ${h.label}`,
                          badge: isAdded ? 'Đã thêm' : '',
                          disabled: isAdded,
                        };
                      },
                    );
                    return (
                      <tr key={field.key}>
                        <td>
                          <strong>{field.label}</strong>
                          {field.required && (
                            <span className="op-dc-req">*</span>
                          )}
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-dc-map-input"
                            value={draftMapping.dcSource[field.key] || ''}
                            placeholder={field.defaultHint}
                            onChange={(e) =>
                              updateDraftDcSource(field.key, e.target.value)
                            }
                          />
                        </td>
                        {detectedHeadersFromFirstFile.length > 0 && (
                          <td>
                            <Select
                              size="compact"
                              className="op-dc-col-picker-trigger"
                              menuClassName="op-dc-col-picker-menu"
                              menuMinWidth={280}
                              searchable
                              searchPlaceholder="Tìm tên hoặc ký tự cột..."
                              placeholder="+ Thêm cột từ file…"
                              ariaLabel={`Chọn nhanh cột file DC cho ${field.label}`}
                              value=""
                              options={quickPickOptions}
                              onChange={(val) => {
                                const sepIdx = String(val || '').indexOf('::');
                                const headerLabel =
                                  sepIdx >= 0 ? val.slice(sepIdx + 2) : val;
                                appendHeaderToDraft(field.key, headerLabel);
                              }}
                            />
                          </td>
                        )}
                        <td style={{textAlign: 'center'}}>
                          <input
                            type="text"
                            className="op-dc-map-input op-dc-map-col-input"
                            value={draftMapping.planDest[field.key] || ''}
                            placeholder={
                              DEFAULT_COLUMN_MAPPING.planDest[field.key]
                            }
                            onChange={(e) =>
                              updateDraftPlanDest(field.key, e.target.value)
                            }
                          />
                        </td>
                        {loadedFiles.length > 0 && (
                          <td style={{textAlign: 'center'}}>
                            {matchedCol ? (
                              <span
                                className="op-badge op-badge-full"
                                title={matchedHeader}
                              >
                                Khớp {matchedCol}
                              </span>
                            ) : (
                              <span className="op-badge op-badge-error">
                                Chưa khớp
                              </span>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="op-dc-map-extra-grid">
              <label className="op-dc-map-extra-field">
                <span>Dòng bắt đầu Plan ship</span>
                <input
                  type="number"
                  min={2}
                  className="op-dc-map-input"
                  value={draftMapping.planDest.minDataRow}
                  onChange={(e) =>
                    updateDraftPlanDest('minDataRow', e.target.value)
                  }
                />
              </label>
              <label className="op-dc-map-extra-field">
                <span>Tên sheet Check sheet PK</span>
                <input
                  type="text"
                  className="op-dc-map-input"
                  value={draftMapping.pkDest.sheetName}
                  onChange={(e) =>
                    updateDraftPkDest('sheetName', e.target.value)
                  }
                />
              </label>
              <label className="op-dc-map-extra-field">
                <span>Dòng bắt đầu PK</span>
                <input
                  type="number"
                  min={2}
                  className="op-dc-map-input"
                  value={draftMapping.pkDest.minDataRow}
                  onChange={(e) =>
                    updateDraftPkDest('minDataRow', e.target.value)
                  }
                />
              </label>
              <label className="op-dc-map-extra-field">
                <span>Cột DN (PK)</span>
                <input
                  type="text"
                  className="op-dc-map-input op-dc-map-col-input"
                  value={draftMapping.pkDest.dn}
                  onChange={(e) => updateDraftPkDest('dn', e.target.value)}
                />
              </label>
              <label className="op-dc-map-extra-field">
                <span>Cột SL Pallet (PK)</span>
                <input
                  type="text"
                  className="op-dc-map-input op-dc-map-col-input"
                  value={draftMapping.pkDest.palletQty}
                  onChange={(e) =>
                    updateDraftPkDest('palletQty', e.target.value)
                  }
                />
              </label>
            </div>

            <div className="op-dc-map-footer">
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => setDraftMapping(DEFAULT_COLUMN_MAPPING)}
              >
                <RotateCcw size={13} />
                Khôi phục mặc định
              </button>
              <div style={{display: 'flex', gap: 8}}>
                <button
                  type="button"
                  className="btn btn-sm"
                  disabled={isSavingMapping}
                  onClick={() => {
                    setDraftMapping(activeMapping);
                    setMappingOpen(false);
                  }}
                >
                  Hủy
                </button>
                <button
                  type="button"
                  className="btn btn-sm btn-primary"
                  disabled={isSavingMapping}
                  onClick={handleSaveMapping}
                >
                  {isSavingMapping ? (
                    <Loader2 size={13} className="op-spin" />
                  ) : (
                    <Save size={13} />
                  )}
                  {isLiveDb
                    ? 'Lưu vào Google Sheets'
                    : 'Lưu cấu hình (Local)'}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Step 1: Upload DC file(s) */}
      <div
        className={`op-dropzone op-dc-dropzone${dragOver && !parsing ? ' is-dragover' : ''}${parsing ? ' is-parsing' : ''}`}
        role="button"
        tabIndex={parsing ? -1 : 0}
        aria-busy={parsing}
        aria-disabled={parsing}
        onClick={() => {
          if (!parsing) fileRef.current?.click();
        }}
        onKeyDown={(e) => {
          if (!parsing && (e.key === 'Enter' || e.key === ' ')) {
            fileRef.current?.click();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          if (!parsing) setDragOver(true);
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragOver(false);
          if (!parsing) parseFiles(e.dataTransfer.files);
        }}
      >
        <div className="op-dc-drop-row">
          <div className="op-dropzone-icon" style={{width: 38, height: 38}}>
            {parsing ? (
              <Loader2 size={18} className="op-spin" />
            ) : loadedFiles.length ? (
              <FileSpreadsheet size={18} />
            ) : (
              <Upload size={18} />
            )}
          </div>
          <div style={{textAlign: 'left', flex: 1, minWidth: 0}}>
            <div className="op-dropzone-title" style={{fontSize: 13.5}}>
              {parsing
                ? parseProgress && parseProgress.total > 1
                  ? `Đang đọc file Shipment DC (${parseProgress.current}/${parseProgress.total})...`
                  : 'Đang đọc & phân tích file Shipment DC...'
                : loadedFiles.length
                  ? `Đã nạp ${loadedFiles.length} file DC (${fmtNum(allRows.length)} dòng)`
                  : 'Chọn hoặc kéo thả file Shipment DC (.xlsm / .xlsx)'}
            </div>
            <div className="op-dropzone-desc op-dc-drop-desc-ellipsis">
              {parsing
                ? parseProgress?.fileName
                  ? `Đang xử lý ngầm: ${parseProgress.fileName}`
                  : 'Đang xử lý ngầm bằng Web Worker — giao diện vẫn mượt.'
                : loadedFiles.length
                  ? loadedFiles
                      .map(
                        (f) =>
                          `${f.fileName} (sheet "${f.sheetName}", dòng ${f.headerRow})`,
                      )
                      .join(' · ')
                  : 'Hỗ trợ chọn nhiều file cùng lúc (CGY4, 4CS4, PKK4...). Mặc định chỉ hiển thị các ngày từ hôm nay trở đi.'}
            </div>
          </div>
          <button
            type="button"
            className="btn btn-sm"
            disabled={parsing}
            onClick={(e) => {
              e.stopPropagation();
              if (!parsing) fileRef.current?.click();
            }}
          >
            {parsing ? (
              <>
                <Loader2 size={13} className="op-spin" />
                Đang đọc...
              </>
            ) : loadedFiles.length ? (
              'Đổi file'
            ) : (
              'Chọn file'
            )}
          </button>
        </div>
        {parsing && (
          <div className="op-dc-progress-track" aria-hidden="true">
            <div className="op-dc-progress-bar" />
          </div>
        )}
      </div>

      {/* Step 2: Select Ship Dates */}
      {dateSummaries.length > 0 && (
        <div className="op-dc-section">
          <div className="op-dc-section-head">
            <span className="op-dc-section-title">
              <Calendar size={14} />
              Bước 2 — Chọn ngày Ship cần làm (Từ hôm nay:{' '}
              {formatDisplayDate(todayIso)}
              {!showPastDates && pastDateCount > 0
                ? ` · Đã ẩn ${pastDateCount} ngày cũ`
                : ''}
              )
            </span>
            <div className="op-page-btns">
              {hasToday && (
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={selectToday}
                >
                  Hôm nay
                </button>
              )}
              <button
                type="button"
                className="btn btn-sm"
                onClick={selectNextWeek}
              >
                Chọn tuần sau
              </button>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() =>
                  setSelectedDates(visibleDateSummaries.map((d) => d.date))
                }
              >
                Tất cả
              </button>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => setSelectedDates([])}
              >
                Bỏ chọn
              </button>
              {pastDateCount > 0 && (
                <button
                  type="button"
                  className={`btn btn-sm${showPastDates ? ' btn-soft' : ''}`}
                  onClick={() => {
                    setShowPastDates((prev) => {
                      const next = !prev;
                      if (!next) {
                        setSelectedDates((sel) =>
                          sel.filter((d) => d >= todayIso),
                        );
                      }
                      return next;
                    });
                  }}
                >
                  {showPastDates
                    ? 'Ẩn ngày cũ'
                    : `Hiện ngày cũ (${pastDateCount})`}
                </button>
              )}
            </div>
          </div>

          <div className="op-dc-date-grid">
            {visibleDateSummaries.map((ds) => {
              const checked = selectedDates.includes(ds.date);
              return (
                <button
                  key={ds.date}
                  type="button"
                  className={`op-dc-date-pill${checked ? ' is-selected' : ''}${ds.isToday ? ' is-today' : ''}${ds.isNextWeek ? ' is-next-week' : ''}${ds.isPast ? ' is-past' : ''}`}
                  onClick={() => toggleDate(ds.date)}
                >
                  <div className="op-dc-date-top">
                    <strong>
                      {formatDisplayDate(ds.date)} ({ds.dayLabel})
                    </strong>
                    <span
                      className={`op-badge ${ds.isToday ? 'op-dc-badge-today' : 'op-dc-badge-week'}`}
                    >
                      {ds.isToday ? 'Hôm nay' : ds.week}
                    </span>
                  </div>
                  <div className="op-dc-date-meta">
                    <span>{ds.rowCount} DN</span>
                    <span>· {fmtNum(ds.totalQty)} pcs</span>
                    {ds.missingDnCount > 0 && (
                      <span className="op-dc-warn-text">
                        · {ds.missingDnCount} thiếu DN
                      </span>
                    )}
                  </div>
                </button>
              );
            })}
          </div>

          <div className="op-dc-toggles">
            <div className="op-dc-toggle-item">
              <label className="op-checkbox-row">
                <input
                  type="checkbox"
                  checked={skipDuplicates}
                  onChange={(e) => setSkipDuplicates(e.target.checked)}
                />
                <span>
                  Bỏ qua dòng có <strong>DN đã tồn tại</strong> trong Plan ship (
                  {preview.dupCount} dòng)
                </span>
              </label>
              <button
                type="button"
                className={`op-help-icon-btn${openHelpKey === 'dup' ? ' is-active' : ''}`}
                aria-label="Giải thích tùy chọn bỏ qua DN đã tồn tại"
                aria-expanded={openHelpKey === 'dup'}
                title="Xem giải thích"
                onClick={() =>
                  setOpenHelpKey((prev) => (prev === 'dup' ? null : 'dup'))
                }
              >
                <Info size={14} />
              </button>
            </div>

            <div className="op-dc-toggle-item">
              <label className="op-checkbox-row">
                <input
                  type="checkbox"
                  checked={skipMissingDn}
                  onChange={(e) => setSkipMissingDn(e.target.checked)}
                />
                <span>
                  Bỏ qua dòng <strong>chưa có số DN</strong> (
                  {preview.missingDnCount} dòng)
                </span>
              </label>
              <button
                type="button"
                className={`op-help-icon-btn${openHelpKey === 'missingDn' ? ' is-active' : ''}`}
                aria-label="Giải thích tùy chọn bỏ qua dòng chưa có số DN"
                aria-expanded={openHelpKey === 'missingDn'}
                title="Xem giải thích"
                onClick={() =>
                  setOpenHelpKey((prev) =>
                    prev === 'missingDn' ? null : 'missingDn',
                  )
                }
              >
                <Info size={14} />
              </button>
            </div>
          </div>

          {openHelpKey && (
            <div className="op-dc-help-card" role="note">
              <div className="op-dc-help-icon">
                <Info size={15} />
              </div>
              <div className="op-dc-help-body">
                {openHelpKey === 'dup' ? (
                  <>
                    <strong>Bỏ qua dòng có DN đã tồn tại trong Plan ship</strong>
                    <p>
                      • <strong>Khi bật (khuyến nghị):</strong> Tự động loại bỏ
                      các dòng có số DN đã có sẵn trên sheet{' '}
                      <code>Plan ship</code> hoặc bị lặp lại ngay trong đợt chọn
                      này, giúp tránh ghi trùng đơn hàng và chia trùng pallet
                      sang <code>Check sheet PK</code>.
                    </p>
                    <p>
                      • <strong>Khi tắt:</strong> Vẫn ghi nối cả các dòng trùng
                      DN (chỉ nên tắt khi cần bổ sung thêm hoặc đang chạy test).
                      Các dòng chưa có số DN sẽ không bị tính là trùng.
                    </p>
                  </>
                ) : (
                  <>
                    <strong>Bỏ qua dòng chưa có số DN</strong>
                    <p>
                      • <strong>Khi bật:</strong> Tạm loại bỏ các dòng trong
                      file DC chưa được cấp số DN (ô DN trống hoặc bằng{' '}
                      <code>0</code>).
                    </p>
                    <p>
                      • <strong>Khi tắt:</strong> Vẫn ghi nối các dòng này vào{' '}
                      <code>Plan ship</code> và chia pallet bình thường; lưu ý{' '}
                      <code>Check sheet PK</code> tra cứu thông tin theo số DN
                      nên các dòng thiếu DN có thể cần điền tay sau.
                    </p>
                  </>
                )}
              </div>
              <button
                type="button"
                className="op-row-btn"
                aria-label="Đóng giải thích"
                onClick={() => setOpenHelpKey(null)}
              >
                <X size={14} />
              </button>
            </div>
          )}
        </div>
      )}

      {/* Step 3: Preview Plan ship + Pallet Split */}
      {selectedDates.length > 0 && (
        <div className="op-dc-section">
          <div className="op-dc-summary-bar">
            <span className="op-badge op-badge-info">
              Sẽ ghi nối: {preview.toAppend.length} dòng Plan ship ·{' '}
              {fmtNum(preview.totalQty)} pcs
            </span>
            <span className="op-badge op-badge-full">
              Chia Check sheet PK: {preview.totalPallets} pallet (
              {preview.fullPallets} Full · {preview.nonFullPallets} Non Full)
            </span>
            {preview.missingMasterCount > 0 ? (
              <span className="op-badge op-badge-error">
                <AlertTriangle size={12} /> {preview.missingMasterCount} dòng
                thiếu Master A1
              </span>
            ) : (
              <span className="op-badge op-badge-full">
                <CheckCircle2 size={12} /> Đủ quy cách A1
              </span>
            )}
          </div>

          <div className="op-table-wrap op-dc-preview-table">
            <table className="op-table">
              <thead>
                <tr>
                  <th>Trạng thái</th>
                  <th className="is-input-col">Ship date</th>
                  <th className="is-input-col">Mã hàng</th>
                  <th className="is-input-col">SL</th>
                  <th className="is-input-col">DN</th>
                  <th className="is-input-col">REMARK (SW)</th>
                  <th className="is-input-col">Country</th>
                  <th className="is-input-col">Forwarder</th>
                  <th className="is-input-col">NCU/CU</th>
                  <th className="is-calc-col">Tách Pallet (PK)</th>
                </tr>
              </thead>
              <tbody>
                {preview.items.slice(0, 150).map((item) => (
                  <tr
                    key={item.raw.id}
                    className={
                      item.excluded
                        ? 'op-dc-row-excluded'
                        : item.computed.missingMaster
                          ? 'is-missing'
                          : ''
                    }
                  >
                    <td className="ctr">
                      {item.isDupExisting || item.isDupInBatch ? (
                        <span className="op-badge op-badge-neutral">
                          {item.excluded ? 'Bỏ (Trùng DN)' : 'Trùng DN'}
                        </span>
                      ) : item.isMissingDn ? (
                        <span className="op-badge op-badge-nonfull">
                          {item.excluded ? 'Bỏ (Thiếu DN)' : 'Thiếu DN'}
                        </span>
                      ) : item.computed.missingMaster ? (
                        <span className="op-badge op-badge-error">
                          Thiếu A1
                        </span>
                      ) : (
                        <span className="op-badge op-badge-full">Mới</span>
                      )}
                    </td>
                    <td className="ctr">
                      {formatDisplayDate(item.raw.shipDate)}
                    </td>
                    <td className="mono">{item.raw.sku}</td>
                    <td className="num">
                      <strong>{fmtNum(item.raw.qty)}</strong>
                    </td>
                    <td className="mono">{item.raw.dn || '—'}</td>
                    <td className="mono">{item.raw.remark || ''}</td>
                    <td className="ctr">{item.raw.country || ''}</td>
                    <td className="ctr">{item.raw.forwarder || ''}</td>
                    <td className="ctr">{item.raw.ncuCu || ''}</td>
                    <td className="ctr mono">
                      {item.parts.length
                        ? item.parts.map((p) => p.qty).join(' + ')
                        : '—'}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {preview.items.length > 150 && (
            <div className="op-form-hint" style={{marginTop: 4}}>
              Đang xem trước 150 / {preview.items.length} dòng (khi xác nhận vẫn
              ghi đầy đủ {preview.toAppend.length} dòng hợp lệ).
            </div>
          )}
          <div className="op-form-hint" style={{marginTop: 6}}>
            {isLiveDb
              ? `Hệ thống chỉ ghi nối xuống các dòng tiếp theo của cột (${planColsSummaryText}) ở Plan ship và cột (${activeMapping.pkDest.dn}, ${activeMapping.pkDest.palletQty}) ở "${activeMapping.pkDest.sheetName}" — toàn bộ dòng cũ và cột công thức đều được giữ nguyên.`
              : 'Dữ liệu sẽ được nối tiếp vào cuối Plan ship và tự tách pallet sang Check sheet PK (không xóa dữ liệu cũ).'}
          </div>
        </div>
      )}
    </Modal>
  );
}
