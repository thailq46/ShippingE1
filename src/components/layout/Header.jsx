import {FolderOpen, Menu, Moon, PanelLeft, Settings, Sun} from 'lucide-react';

export function Header({
  activeView,
  templateCount,
  isCollapsed,
  isDark,
  isImportingShipment,
  onToggleCollapse,
  onOpenMobile,
  onToggleTheme,
  onOpenTemplates,
  onOpenConfig,
}) {
  const title =
    activeView === 'dashboard'
      ? 'Dashboard'
      : activeView === 'orderPacking'
        ? 'Order Packing & Chia Pallet'
        : 'Hệ thống Tạo Biên Bản Giao Hàng Tự Động';

  return (
    <header className="app-header">
      <div className="app-header-inner">
        <div className="header-left">
          <button
            type="button"
            className="icon-btn mobile-menu-btn"
            aria-label="Mở menu điều hướng"
            onClick={onOpenMobile}
          >
            <Menu size={20} />
          </button>

          <button
            type="button"
            className="icon-btn collapse-sidebar-btn"
            aria-label={isCollapsed ? 'Mở rộng sidebar' : 'Thu gọn sidebar'}
            aria-expanded={!isCollapsed}
            title={isCollapsed ? 'Mở rộng sidebar' : 'Thu gọn sidebar'}
            onClick={onToggleCollapse}
          >
            <PanelLeft size={18} />
          </button>

          <div className="header-title-wrap">
            <h1 className="header-page-title">{title}</h1>
          </div>
        </div>

        <div className="header-actions">
          {activeView === 'delivery' && (
            <div className="header-quick-group">
              <button
                type="button"
                className="btn btn-sm"
                onClick={onOpenTemplates}
              >
                <FolderOpen size={15} />
                <span className="btn-label-text">Kho Template</span>
                <span className="badge-count">{templateCount} mẫu</span>
              </button>
              <button
                type="button"
                className="btn btn-sm"
                disabled={isImportingShipment}
                onClick={onOpenConfig}
              >
                <Settings size={15} />
                <span className="btn-label-text">Cấu hình cột</span>
              </button>
            </div>
          )}

          <button
            type="button"
            className="icon-btn theme-toggle-btn"
            aria-label="Đổi giao diện sáng tối"
            title="Đổi giao diện sáng / tối"
            onClick={onToggleTheme}
          >
            {isDark ? <Sun size={18} /> : <Moon size={18} />}
          </button>

          <div className="header-avatar-chip">
            <span className="header-avatar-dot" aria-hidden="true">
              G1
            </span>
            <span className="header-avatar-name">Shipping WH</span>
          </div>
        </div>
      </div>
    </header>
  );
}
