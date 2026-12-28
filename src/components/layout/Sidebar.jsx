import {
  FileText,
  FolderOpen,
  LayoutGrid,
  Settings,
  Sun,
  X,
} from 'lucide-react';

export function Sidebar({
  activeView,
  onNavigate,
  tripCount,
  templateCount,
  isMobileOpen,
  onCloseMobile,
  onOpenTemplates,
  onOpenConfig,
  onToggleTheme,
}) {
  return (
    <>
      <div
        className={`sidebar-backdrop${isMobileOpen ? ' open' : ''}`}
        onClick={onCloseMobile}
      />

      <aside
        className={`app-sidebar${isMobileOpen ? ' mobile-open' : ''}`}
        aria-label="Điều hướng chính"
      >
        <div className="sidebar-brand">
          <a
            href="#dashboard"
            className="sidebar-brand-link"
            onClick={(e) => {
              e.preventDefault();
              onNavigate('dashboard');
            }}
          >
            <div className="sidebar-logo" aria-hidden="true">
              <FileText size={19} strokeWidth={2.2} />
            </div>
            <div className="sidebar-brand-text">
              <span className="sidebar-brand-name">DeliveryHub</span>
              <span className="sidebar-brand-sub">Fushan Technology VN</span>
            </div>
          </a>
          <button
            type="button"
            className="sidebar-mobile-close"
            aria-label="Đóng menu"
            onClick={onCloseMobile}
          >
            <X size={18} />
          </button>
        </div>

        <nav className="sidebar-nav" aria-label="Menu điều hướng">
          <div className="sidebar-group">
            <div className="sidebar-group-label">Tổng quan</div>
            <button
              type="button"
              className={`nav-item${activeView === 'dashboard' ? ' active' : ''}`}
              data-tooltip="Dashboard"
              aria-current={activeView === 'dashboard' ? 'page' : undefined}
              onClick={() => onNavigate('dashboard')}
            >
              <span className="nav-icon" aria-hidden="true">
                <LayoutGrid size={18} />
              </span>
              <span className="nav-label">Dashboard</span>
            </button>

            <button
              type="button"
              className={`nav-item nav-item-multiline${activeView === 'delivery' ? ' active' : ''}`}
              data-tooltip="Hệ thống Tạo Biên Bản Giao Hàng Tự Động"
              aria-current={activeView === 'delivery' ? 'page' : undefined}
              onClick={() => onNavigate('delivery')}
            >
              <span className="nav-icon" aria-hidden="true">
                <FileText size={18} />
              </span>
              <span className="nav-label">
                Hệ thống Tạo Biên Bản Giao Hàng Tự Động
              </span>
              {tripCount > 0 && <span className="nav-badge">{tripCount}</span>}
            </button>
          </div>

          <div className="sidebar-group">
            <div className="sidebar-group-label">Cấu hình</div>
            <button
              type="button"
              className="nav-item"
              data-tooltip={`Kho Template (${templateCount} mẫu)`}
              onClick={() => {
                onCloseMobile();
                onOpenTemplates();
              }}
            >
              <span className="nav-icon" aria-hidden="true">
                <FolderOpen size={18} />
              </span>
              <span className="nav-label">Kho Template</span>
              <span className="nav-badge">{templateCount}</span>
            </button>

            <button
              type="button"
              className="nav-item"
              data-tooltip="Cấu hình cột Shipment"
              onClick={() => {
                onCloseMobile();
                onOpenConfig();
              }}
            >
              <span className="nav-icon" aria-hidden="true">
                <Settings size={18} />
              </span>
              <span className="nav-label">Cấu hình cột Shipment</span>
            </button>
          </div>

          <div className="sidebar-group sidebar-group-bottom">
            <button
              type="button"
              className="nav-item"
              data-tooltip="Chuyển giao diện sáng / tối"
              onClick={onToggleTheme}
            >
              <span className="nav-icon" aria-hidden="true">
                <Sun size={18} />
              </span>
              <span className="nav-label">Sáng / Tối</span>
            </button>
          </div>
        </nav>

        <div className="sidebar-footer">
          <div className="sidebar-avatar" aria-hidden="true">
            WH
          </div>
          <div className="sidebar-user-meta">
            <div className="sidebar-user-name">G-E1 Shipping WH</div>
            <div className="sidebar-user-role">Lê Quang Thái · Local App</div>
          </div>
        </div>
      </aside>
    </>
  );
}
