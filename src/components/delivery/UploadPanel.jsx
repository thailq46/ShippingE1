import {AlertCircle, CheckCircle2, Loader2, Upload} from 'lucide-react';
import {useState} from 'react';
import {formatQuantity} from '../../utils/format';

export function UploadPanel({
  truckInputRef,
  shipmentInputRef,
  truckStatus,
  isImportingTruck,
  isImportingShipment,
  shipmentFiles,
  modelTotals,
  tripsCount,
  onTruckUpload,
  onShipmentUpload,
}) {
  const [truckDrag, setTruckDrag] = useState(false);
  const [shipmentDrag, setShipmentDrag] = useState(false);

  const totalRows = shipmentFiles.reduce(
    (sum, f) => sum + (Number.isFinite(f.rows) ? f.rows : 0),
    0,
  );
  const pendingCount = shipmentFiles.filter(
    (f) => f.state === 'loading' || f.status === 'Đang đọc...',
  ).length;
  const failedCount = shipmentFiles.filter(
    (f) => f.state === 'error' || f.status.startsWith('Lỗi:'),
  ).length;
  const doneCount = shipmentFiles.length - pendingCount;
  const progressPct =
    shipmentFiles.length > 0
      ? Math.round((doneCount / shipmentFiles.length) * 100)
      : 0;
  const isBusyShipment = Boolean(isImportingShipment || pendingCount > 0);

  const summaryParts = [`${shipmentFiles.length} file`];
  if (totalRows > 0)
    summaryParts.push(`${totalRows.toLocaleString('vi-VN')} dòng DN/GPN`);
  if (pendingCount > 0) summaryParts.push(`${pendingCount} đang đọc`);
  if (failedCount > 0) summaryParts.push(`${failedCount} lỗi`);

  const hasShipmentItems = shipmentFiles.some(
    (f) => Array.isArray(f.items) && f.items.length > 0,
  );

  return (
    <div className="workspace-upload-grid">
      {/* Step 1: Truck Info */}
      <div className="card">
        <div className="card-header">
          <div className="card-title">
            <span className="step-pill">1</span>
            Dữ liệu TRUCK INFO (Excel)
          </div>
          <button
            className="btn btn-sm"
            type="button"
            disabled={isImportingTruck}
            onClick={() => truckInputRef.current?.click()}
          >
            Chọn file Excel
          </button>
        </div>

        <input
          ref={truckInputRef}
          type="file"
          accept=".xls,.xlsx,.xlsm"
          hidden
          disabled={isImportingTruck}
          onChange={(e) => {
            onTruckUpload(e.target.files);
            e.target.value = '';
          }}
        />

        <div
          className={`dropzone truck-info-dropzone${truckDrag ? ' dragover' : ''}`}
          role="button"
          tabIndex={0}
          aria-label="Chọn hoặc kéo thả file TRUCK INFO"
          onClick={() => truckInputRef.current?.click()}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              truckInputRef.current?.click();
            }
          }}
          onDragOver={(e) => {
            e.preventDefault();
            setTruckDrag(true);
          }}
          onDragLeave={() => setTruckDrag(false)}
          onDrop={(e) => {
            e.preventDefault();
            setTruckDrag(false);
            onTruckUpload(e.dataTransfer.files);
          }}
        >
          <div className="dropzone-icon" aria-hidden="true">
            <Upload size={24} />
          </div>
          <p>Kéo thả hoặc chọn file TRUCK INFO</p>
          <span>Hỗ trợ .xls, .xlsx, .xlsm · Đọc sheet đầu tiên</span>
        </div>

        <div
          className={`parse-summary${truckStatus.state === 'error' ? ' is-error' : ''}${truckStatus.state === 'loading' ? ' is-loading' : ''}`}
          aria-live="polite"
        >
          <span>{truckStatus.message}</span>
          <span>{truckStatus.detail}</span>
        </div>
      </div>

      {/* Step 2: Shipment Files */}
      <div className="card">
        <div className="card-header">
          <div className="card-title">
            <span className="step-pill">2</span>
            Dữ liệu SHIPMENT
          </div>
          <span className="upload-header-summary">
            {isBusyShipment && (
              <Loader2
                size={13}
                className="upload-spin-icon"
                aria-hidden="true"
              />
            )}
            {summaryParts.join(' • ')}
          </span>
        </div>

        <div
          className={`dropzone${shipmentDrag ? ' dragover' : ''}${isBusyShipment ? ' is-loading' : ''}`}
          onClick={() => shipmentInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setShipmentDrag(true);
          }}
          onDragLeave={() => setShipmentDrag(false)}
          onDrop={(e) => {
            e.preventDefault();
            setShipmentDrag(false);
            onShipmentUpload(e.dataTransfer.files);
          }}
        >
          <input
            ref={shipmentInputRef}
            type="file"
            multiple
            accept=".xlsx,.xlsm,.xls"
            hidden
            onChange={(e) => {
              onShipmentUpload(e.target.files);
              e.target.value = '';
            }}
          />
          <div className="dropzone-icon" aria-hidden="true">
            {isBusyShipment ? (
              <Loader2 size={24} className="upload-spin-icon" />
            ) : (
              <Upload size={24} />
            )}
          </div>
          <p>
            {isBusyShipment
              ? `Đang đọc ${pendingCount || 1} file Shipment ở chế độ nền...`
              : 'Kéo thả nhiều file Shipment vào đây'}
          </p>
          <span>
            {isBusyShipment
              ? 'Bạn vẫn có thể bấm chọn chuyến và thao tác bình thường trong khi chờ'
              : 'Ghép theo Ship Date và ngày Shipment; lấy GPN, cộng SHIPPING QTY'}
          </span>
        </div>

        {isBusyShipment && (
          <div
            className="upload-progress-track"
            role="progressbar"
            aria-label="Tiến độ đọc file Shipment"
            aria-valuemin={0}
            aria-valuemax={100}
            aria-valuenow={progressPct}
          >
            <div
              className="upload-progress-fill"
              style={{width: `${Math.max(12, progressPct)}%`}}
            />
          </div>
        )}

        <div className="file-list">
          {shipmentFiles.length === 0 ? (
            <div className="file-empty">Chưa có file Shipment.</div>
          ) : (
            shipmentFiles.map((f) => {
              const isLoading =
                f.state === 'loading' || f.status === 'Đang đọc...';
              const isError =
                f.state === 'error' || f.status.startsWith('Lỗi:');
              return (
                <div
                  className={`file-item${isLoading ? ' is-loading' : ''}${isError ? ' is-error' : ''}`}
                  key={f.id}
                >
                  <div className="file-item-left">
                    <span className="file-ext">{f.ext}</span>
                    <span className="file-name" title={f.name}>
                      {f.name}
                    </span>
                  </div>
                  <span
                    className={`file-meta${isError ? ' file-meta-error' : ''}${isLoading ? ' file-meta-loading' : ''}`}
                  >
                    {isLoading ? (
                      <Loader2
                        size={13}
                        className="upload-spin-icon"
                        aria-hidden="true"
                      />
                    ) : isError ? (
                      <AlertCircle size={13} aria-hidden="true" />
                    ) : (
                      <CheckCircle2
                        size={13}
                        className="file-done-icon"
                        aria-hidden="true"
                      />
                    )}
                    <span>{f.status}</span>
                  </span>
                </div>
              );
            })
          )}
        </div>

        <div className="shipment-totals" aria-live="polite">
          {tripsCount === 0 ? (
            <div className="shipment-summary-empty">
              {hasShipmentItems
                ? 'Tải file TRUCK INFO để tính tổng theo các chuyến và ngày Shipment khớp.'
                : 'Tổng Qty pcs sẽ hiển thị sau khi tải dữ liệu.'}
            </div>
          ) : modelTotals.length === 0 ? (
            <div className="shipment-summary-empty">
              {hasShipmentItems
                ? 'Chưa có dòng Shipment nào khớp DN và ngày của các chuyến.'
                : 'Chưa có file Shipment để tính tổng Qty pcs.'}
            </div>
          ) : (
            <div
              className="shipment-model-chips"
              aria-label="Tổng Qty pcs theo model"
            >
              {modelTotals.map((item, idx) => {
                const hue = Math.round((230 + idx * 137.508) % 360);
                return (
                  <span
                    key={item.model}
                    className={`shipment-model-chip${item.missingModel ? ' shipment-model-chip-missing' : ''}`}
                    style={{'--model-hue': hue}}
                  >
                    <strong>{item.model}</strong>
                    <span>{formatQuantity(item.quantity)} pcs</span>
                  </span>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
