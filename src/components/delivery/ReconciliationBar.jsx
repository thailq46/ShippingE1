import {AlertCircle, CheckCircle2, Download, FileSpreadsheet} from 'lucide-react';
import {getTripMetricLabel, getTripMetricValue} from '../../utils/tripMetrics';

export function ReconciliationBar({
  trip,
  isBlank,
  totalTrips,
  onExportCurrent,
  onExportAll,
}) {
  const metricValue = getTripMetricValue(trip);
  const metricLabel = getTripMetricLabel(trip);
  const totalMatches = metricValue === trip.totalPalletExpected;
  const canReconcile = !isBlank && trip.sourceTotalAvailable;
  const isWarning = canReconcile && !totalMatches;

  return (
    <div className={`recon-bar${isWarning ? ' warning' : ''}`}>
      <div className="recon-info">
        {isWarning ? <AlertCircle size={18} /> : <CheckCircle2 size={18} />}
        <span>
          {isBlank
            ? 'Biên bản trống — chưa có dữ liệu để đối soát.'
            : !canReconcile
              ? `Tổng Pallet qty = ${metricValue} ${metricLabel} • File không có TOTAL PALET để đối chiếu.`
              : totalMatches
                ? `Đối soát khớp: Tổng Pallet qty = ${metricValue} ${metricLabel} • TOTAL PALET = ${trip.totalPalletExpected}`
                : `Cảnh báo lệch số liệu: Tổng Pallet qty = ${metricValue} ${metricLabel}, khác TOTAL PALET = ${trip.totalPalletExpected} trong file TRUCK INFO.`}
        </span>
      </div>

      <div className="export-actions">
        <button
          type="button"
          className="btn btn-sm btn-primary"
          onClick={onExportCurrent}
        >
          <Download size={15} />
          Xuất Excel chuyến này
        </button>
        <button
          type="button"
          className="btn btn-sm btn-emerald"
          onClick={onExportAll}
        >
          <FileSpreadsheet size={15} />
          Xuất tất cả chuyến ({totalTrips})
        </button>
      </div>
    </div>
  );
}
