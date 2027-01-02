import {FolderOpen, LogIn, Menu, Moon, PanelLeft, Settings, Sun} from 'lucide-react';
import {formatRemainingTime} from '../modals/LoginModal';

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
  auth,
  onOpenLogin,
}) {
  const title =
    activeView === 'dashboard'
      ? 'Dashboard'
      : activeView === 'settings'
        ? auth?.isSuperAdmin
          ? 'Cài đặt hệ thống'
          : 'Không tìm thấy trang'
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
              {auth?.isSuperAdmin && (
                <button
                  type="button"
                  className="btn btn-sm"
                  disabled={isImportingShipment}
                  onClick={onOpenConfig}
                >
                  <Settings size={15} />
                  <span className="btn-label-text">Cấu hình cột</span>
                </button>
              )}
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

          {auth?.isAuthenticated ? (
            <button
              type="button"
              className={`header-auth-chip${auth.isAdmin ? ' is-admin' : ''}`}
              title={`Tài khoản ${auth.user?.displayName} (${auth.isSuperAdmin ? 'Super Admin' : auth.isAdmin ? 'Admin' : 'User'}) — Nhấn để quản lý hoặc đăng xuất`}
              onClick={onOpenLogin}
            >
              <span className="auth-role-dot" aria-hidden="true">
                {auth.isSuperAdmin ? 'SA' : auth.isAdmin ? 'A' : 'U'}
              </span>
              <span className="header-avatar-name">
                {auth.user?.displayName || auth.user?.username}
              </span>
              <span
                className={`header-auth-timer${auth.remainingSec <= 120 ? ' is-warn' : ''}`}
              >
                {formatRemainingTime(auth.remainingSec)}
              </span>
            </button>
          ) : (
            <button
              type="button"
              className="btn btn-sm header-auth-btn"
              onClick={onOpenLogin}
            >
              <LogIn size={14} />
              <span className="btn-label-text">Đăng nhập</span>
            </button>
          )}
        </div>
      </div>
    </header>
  );
}
