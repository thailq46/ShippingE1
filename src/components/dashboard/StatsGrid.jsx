import {FileText, FolderPlus, Package, Truck} from 'lucide-react';

export function StatsGrid({stats}) {
  const cards = [
    {
      label: 'Tổng chuyến xe',
      value: stats.totalTrips.toLocaleString('vi-VN'),
      note:
        stats.activeCarriers > 0
          ? `${stats.activeCarriers} / ${stats.templateCount} hãng có chuyến`
          : `Sẵn sàng ${stats.templateCount} mẫu hãng`,
      tone: 'purple',
      Icon: Truck,
    },
    {
      label: 'Tổng Pallet (PLTS)',
      value: stats.totalPallets.toLocaleString('vi-VN'),
      note:
        stats.totalTrips > 0
          ? `${stats.signedTrips} chuyến đã ký kho`
          : 'Chưa có dữ liệu TRUCK INFO',
      tone: 'green',
      Icon: Package,
    },
    {
      label: 'Tổng hóa đơn (INV)',
      value: stats.totalInvoices.toLocaleString('vi-VN'),
      note:
        stats.totalTrips > 0
          ? `${stats.matchedTrips} / ${stats.totalTrips} chuyến đã ghép GPN`
          : 'Tự động gom theo Forwarder & giờ',
      tone: 'sky',
      Icon: FileText,
    },
    {
      label: 'File Shipment đã tải',
      value: stats.shipmentFileCount.toLocaleString('vi-VN'),
      note:
        stats.shipmentFileCount > 0
          ? `${stats.totalShipmentRows.toLocaleString('vi-VN')} dòng DN/GPN hợp lệ`
          : 'Hỗ trợ .xlsx, .xlsm, .xls',
      tone: 'amber',
      Icon: FolderPlus,
    },
  ];

  return (
    <div className="ev-stats-grid">
      {cards.map(({label, value, note, tone, Icon}) => (
        <div className="ev-stat-card" key={label}>
          <div>
            <div className="ev-stat-label">{label}</div>
            <div className="ev-stat-value">{value}</div>
            <div className="ev-stat-note">{note}</div>
          </div>
          <div className={`ev-stat-icon ${tone}`} aria-hidden="true">
            <Icon size={20} />
          </div>
        </div>
      ))}
    </div>
  );
}
