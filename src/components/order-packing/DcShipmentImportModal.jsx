import {
  AlertTriangle,
  Calendar,
  CheckCircle2,
  FileSpreadsheet,
  Info,
  Layers,
  Loader2,
  Upload,
  X,
} from 'lucide-react';
import {useMemo, useRef, useState} from 'react';
import {
  buildA1Map,
  computePlanShipRow,
  formatDisplayDate,
  getExcelWeekNum,
  getNextWeekRange,
  parseDcShipmentFile,
  splitQtyIntoPallets,
} from '../../services/orderPacking';
import {Modal} from '../common/Modal';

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
  onCommit,
  showToast,
}) {
  const fileRef = useRef(null);
  const [parsing, setParsing] = useState(false);
  const [loadedFiles, setLoadedFiles] = useState([]); // array of parseDcShipmentFile results
  const [selectedDates, setSelectedDates] = useState([]);
  const [showPastDates, setShowPastDates] = useState(false);
  const [skipDuplicates, setSkipDuplicates] = useState(true);
  const [skipMissingDn, setSkipMissingDn] = useState(false);
  const [openHelpKey, setOpenHelpKey] = useState(null); // 'dup' | 'missingDn' | null
  const [dragOver, setDragOver] = useState(false);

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

  const parseFiles = async (fileList) => {
    const files = [...(fileList || [])];
    if (!files.length) return;
    setParsing(true);
    try {
      const results = [];
      for (const file of files) {
        const buffer = await file.arrayBuffer();
        const parsed = parseDcShipmentFile(buffer, file.name);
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

      // Mặc định chỉ hiển thị & chọn các ngày >= ngày hiện tại:
      // - Có đúng ngày hôm nay → chọn ngày hôm nay
      // - Không có → ưu tiên các ngày tuần sau (> hôm nay), hoặc toàn bộ ngày > hôm nay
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
    } catch (err) {
      console.error('DC Shipment parse error:', err);
      showToast?.(`Lỗi đọc file Shipment DC: ${err?.message || err}`);
    } finally {
      setParsing(false);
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

          {isLiveDb && (
            <button
              type="button"
              className="btn"
              disabled={isAppending || preview.toAppend.length === 0}
              onClick={() => handleConfirm(false)}
              title="Chỉ nối thêm vào giao diện web để xem thử (không ghi vào Google Sheets)"
            >
              Chỉ thêm tạm trên web
            </button>
          )}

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

      {/* Mapping hint */}
      <div className="op-dc-mapping-note">
        <strong>Mapping cột vàng tự động (Plan ship ← DC):</strong>{' '}
        <code>Ship date ← Ship Date</code> · <code>Mã hàng ← GPN</code> ·{' '}
        <code>Q&apos;ty ← SHIPPING QTY</code> · <code>DN ← DN</code> ·{' '}
        <code>REMARK ← SW</code> · <code>Country ← Destination country</code> ·{' '}
        <code>Fowarder ← Fowarder</code> · <code>NCU/CU ← CU/NCU</code>
      </div>

      {/* Step 1: Upload DC file(s) */}
      <div
        className={`op-dropzone op-dc-dropzone${dragOver ? ' is-dragover' : ''}`}
        role="button"
        tabIndex={0}
        onClick={() => fileRef.current?.click()}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') fileRef.current?.click();
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setDragOver(true);
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragOver(false);
          parseFiles(e.dataTransfer.files);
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
          <div style={{textAlign: 'left', flex: 1}}>
            <div className="op-dropzone-title" style={{fontSize: 13.5}}>
              {loadedFiles.length
                ? `Đã nạp ${loadedFiles.length} file DC (${fmtNum(allRows.length)} dòng)`
                : 'Chọn hoặc kéo thả file Shipment DC (.xlsm / .xlsx)'}
            </div>
            <div className="op-dropzone-desc">
              {loadedFiles.length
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
            onClick={(e) => {
              e.stopPropagation();
              fileRef.current?.click();
            }}
          >
            {loadedFiles.length ? 'Đổi file' : 'Chọn file'}
          </button>
        </div>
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
              ? 'Hệ thống chỉ ghi nối xuống các dòng tiếp theo của cột vàng (D, H, I, J, K, L, M, V) ở Plan ship và cột H, O ở Check sheet PK — toàn bộ dòng cũ và cột công thức đều được giữ nguyên.'
              : 'Dữ liệu sẽ được nối tiếp vào cuối Plan ship và tự tách pallet sang Check sheet PK (không xóa dữ liệu cũ).'}
          </div>
        </div>
      )}
    </Modal>
  );
}
