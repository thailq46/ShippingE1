import {FilePlus2, FolderOpen, PackageCheck, Settings, Upload} from 'lucide-react';

export function QuickActionsCard({
  templateCount,
  isSuperAdmin = false,
  onUploadTruck,
  onUploadShipment,
  onOpenTemplates,
  onOpenConfig,
  onOpenOrderPacking,
}) {
  const actions = [
    {label: 'Tải TRUCK INFO', Icon: Upload, onClick: onUploadTruck},
    {label: 'Tải SHIPMENT', Icon: FilePlus2, onClick: onUploadShipment},
    {
      label: `Kho Template (${templateCount})`,
      Icon: FolderOpen,
      onClick: onOpenTemplates,
    },
    isSuperAdmin
      ? {label: 'Cấu hình cột', Icon: Settings, onClick: onOpenConfig}
      : {
          label: 'Order Packing',
          Icon: PackageCheck,
          onClick: onOpenOrderPacking,
        },
  ];

  return (
    <div className="card">
      <div className="card-header">
        <h3 className="card-title">Thao tác nhanh</h3>
      </div>
      <div className="ev-quick-grid">
        {actions.map(({label, Icon, onClick}) => (
          <button
            type="button"
            className="ev-quick-btn"
            key={label}
            onClick={onClick}
          >
            <Icon size={18} />
            <span>{label}</span>
          </button>
        ))}
      </div>
    </div>
  );
}
