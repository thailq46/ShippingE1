import {Play, Upload} from 'lucide-react';

export function HeroCard({stats, onOpenDelivery, onQuickTruckUpload}) {
  const progressLabel =
    stats.totalTrips > 0
      ? `${stats.matchedTrips} / ${stats.totalTrips} chuyến đã ghép Shipment`
      : `0 / ${stats.templateCount} mẫu có chuyến`;

  const carrierPreviewNames = (stats.byCarrier || [])
    .slice(0, 6)
    .map((c) => c.label)
    .join(', ');
  const extraCount = Math.max(0, (stats.byCarrier || []).length - 6);
  const carrierListText =
    extraCount > 0
      ? `${carrierPreviewNames} và ${extraCount} hãng khác`
      : carrierPreviewNames;

  const description =
    stats.totalTrips > 0
      ? `Đã đọc ${stats.totalTrips} chuyến xe (${stats.totalInvoices} INV · ${stats.totalPallets} Pallet) và ${stats.signedTrips} chuyến đã ký xác nhận kho.`
      : `Sẵn sàng ${stats.templateCount} mẫu biên bản giao hàng (${carrierListText}). Tải file TRUCK INFO để bắt đầu.`;

  const stripLabel =
    stats.totalTrips > 0
      ? 'Trạng thái xử lý gần nhất'
      : 'Bắt đầu phiên làm việc';

  const latest = stats.trips[0];
  const stripTitle = latest
    ? `Chuyến ${latest.displayForwarder || latest.forwarder} · ${latest.sheetTab || latest.dateStr} · Biển số ${latest.plate || '—'}`
    : 'Mở Hệ thống Tạo Biên Bản Giao Hàng Tự Động để tải file TRUCK INFO và Shipment';

  return (
    <div className="ev-hero">
      <div className="ev-hero-top">
        <div className="ev-hero-main">
          <p className="ev-hero-eyebrow">
            Xin chào · Fushan Technology (Viet Nam) LLC
          </p>
          <h2 className="ev-hero-title">
            Trung tâm Quản lý Biên Bản Giao Hàng
          </h2>
          <div className="ev-hero-progress-wrap">
            <div className="ev-progress-track">
              <div
                className="ev-progress-fill"
                style={{width: `${stats.progressPct}%`}}
              />
            </div>
            <span className="ev-hero-progress-label">{progressLabel}</span>
          </div>
          <p className="ev-hero-desc">{description}</p>
        </div>
      </div>

      <div className="ev-hero-action-strip">
        <div className="ev-hero-strip-info">
          <p className="ev-hero-strip-label">{stripLabel}</p>
          <p className="ev-hero-strip-title">{stripTitle}</p>
        </div>
        <div className="ev-hero-strip-actions">
          <button type="button" className="btn" onClick={onQuickTruckUpload}>
            <Upload size={15} />
            Tải TRUCK INFO
          </button>
          <button
            type="button"
            className="btn btn-primary"
            onClick={onOpenDelivery}
          >
            <Play size={15} />
            Mở Tạo Biên Bản
          </button>
        </div>
      </div>
    </div>
  );
}
