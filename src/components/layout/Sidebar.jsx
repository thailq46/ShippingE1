import {
  ChevronDown,
  Columns3,
  FileText,
  FolderOpen,
  LayoutGrid,
  PackageCheck,
  PenLine,
  Settings,
  ShieldCheck,
  SlidersHorizontal,
  X,
} from 'lucide-react';
import {useState} from 'react';

const CONFIG_MENU_KEY = 'deliveryHub.sidebarConfigOpen';

function loadConfigOpen() {
  try {
    const saved = window.localStorage.getItem(CONFIG_MENU_KEY);
    if (saved === '0') return false;
  } catch {
    // ignore storage errors
  }
  return true;
}

export function Sidebar({
  activeView,
  onNavigate,
  tripCount,
  packingPalletCount = 0,
  templateCount,
  hasDefaultSignature,
  isSuperAdmin = false,
  isMobileOpen,
  onCloseMobile,
  onOpenTemplates,
  onOpenConfig,
  onOpenPageSetup,
  onOpenDefaultSignature,
}) {
  const [configOpen, setConfigOpen] = useState(loadConfigOpen);

  const toggleConfigMenu = () => {
    setConfigOpen((prev) => {
      const next = !prev;
      try {
        window.localStorage.setItem(CONFIG_MENU_KEY, next ? '1' : '0');
      } catch {
        // ignore storage errors
      }
      return next;
    });
  };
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
              <span className="sidebar-brand-name">SHIPPING G-E1 WH</span>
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

            <button
              type="button"
              className={`nav-item${activeView === 'orderPacking' ? ' active' : ''}`}
              data-tooltip="Order Packing & Chia Pallet"
              aria-current={activeView === 'orderPacking' ? 'page' : undefined}
              onClick={() => onNavigate('orderPacking')}
            >
              <span className="nav-icon" aria-hidden="true">
                <PackageCheck size={18} />
              </span>
              <span className="nav-label">Order Packing</span>
              {packingPalletCount > 0 && (
                <span className="nav-badge">{packingPalletCount}</span>
              )}
            </button>
          </div>

          <div className="sidebar-group">
            <button
              type="button"
              className={`nav-item nav-parent${configOpen ? ' is-open' : ''}`}
              data-tooltip="Cấu hình"
              aria-expanded={configOpen}
              onClick={toggleConfigMenu}
            >
              <span className="nav-icon" aria-hidden="true">
                <Settings size={18} />
              </span>
              <span className="nav-label">Cấu hình</span>
              <ChevronDown
                size={16}
                className="nav-chevron"
                aria-hidden="true"
              />
            </button>

            <div
              className={`sidebar-submenu${configOpen ? ' is-open' : ''}`}
              role="group"
              aria-label="Các mục cấu hình"
            >
              <div className="sidebar-submenu-inner">
                <button
                  type="button"
                  className="nav-item nav-child"
                  data-tooltip={`Kho Template (${templateCount} mẫu)`}
                  onClick={() => {
                    onCloseMobile();
                    onOpenTemplates();
                  }}
                >
                  <span className="nav-icon" aria-hidden="true">
                    <FolderOpen size={17} />
                  </span>
                  <span className="nav-label">Kho Template</span>
                  <span className="nav-badge">{templateCount}</span>
                </button>

                {isSuperAdmin && (
                  <button
                    type="button"
                    className={`nav-item nav-child${activeView === 'settings' ? ' active' : ''}`}
                    data-tooltip="Cài đặt hệ thống (Super Admin)"
                    aria-current={activeView === 'settings' ? 'page' : undefined}
                    onClick={() => onNavigate('settings')}
                  >
                    <span className="nav-icon" aria-hidden="true">
                      <ShieldCheck size={17} />
                    </span>
                    <span className="nav-label">Cài đặt hệ thống</span>
                  </button>
                )}

                {isSuperAdmin && (
                  <button
                    type="button"
                    className="nav-item nav-child"
                    data-tooltip="Cấu hình cột Shipment"
                    onClick={() => {
                      onCloseMobile();
                      onOpenConfig();
                    }}
                  >
                    <span className="nav-icon" aria-hidden="true">
                      <Columns3 size={17} />
                    </span>
                    <span className="nav-label">Cấu hình cột Shipment</span>
                  </button>
                )}

                <button
                  type="button"
                  className="nav-item nav-child"
                  data-tooltip="Cài đặt trang in & căn lề (Web + Excel)"
                  onClick={() => {
                    onCloseMobile();
                    onOpenPageSetup?.();
                  }}
                >
                  <span className="nav-icon" aria-hidden="true">
                    <SlidersHorizontal size={17} />
                  </span>
                  <span className="nav-label">Cài đặt trang in</span>
                </button>

                <button
                  type="button"
                  className="nav-item nav-child"
                  data-tooltip="Cập nhật chữ ký mặc định cho mọi biên bản"
                  onClick={() => {
                    onCloseMobile();
                    onOpenDefaultSignature?.();
                  }}
                >
                  <span className="nav-icon" aria-hidden="true">
                    <PenLine size={17} />
                  </span>
                  <span className="nav-label">Chữ ký mặc định</span>
                  {hasDefaultSignature && (
                    <span className="nav-badge">Đã cài</span>
                  )}
                </button>
              </div>
            </div>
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
