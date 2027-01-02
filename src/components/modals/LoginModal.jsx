import {
  Clock,
  Eye,
  EyeOff,
  KeyRound,
  Loader2,
  Lock,
  LogIn,
  LogOut,
  ShieldCheck,
  User,
  UserPlus,
  Users,
} from 'lucide-react';
import {useEffect, useLayoutEffect, useRef, useState} from 'react';
import {useConfirm} from '../common/ConfirmDialog';
import {Modal} from '../common/Modal';
import {Select} from '../common/Select';

const ROLE_OPTIONS = [
  {value: 'user', label: 'User', dot: '#64748b'},
  {value: 'admin', label: 'Admin', dot: '#10b981'},
];

export function formatRemainingTime(totalSec) {
  const s = Math.max(0, Math.floor(totalSec || 0));
  const mm = String(Math.floor(s / 60)).padStart(2, '0');
  const ss = String(s % 60).padStart(2, '0');
  return `${mm}:${ss}`;
}

export function LoginModal({open, auth, onClose, showToast}) {
  const confirm = useConfirm();
  const [tab, setTab] = useState('account'); // 'account' | 'password' | 'users'
  const [togglingUsername, setTogglingUsername] = useState('');
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [showPwd, setShowPwd] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');

  // Change password state
  const [oldPassword, setOldPassword] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [pwdSaving, setPwdSaving] = useState(false);

  // Admin users state
  const [usersList, setUsersList] = useState([]);
  const [usersLoading, setUsersLoading] = useState(false);
  const [newUserForm, setNewUserForm] = useState({
    username: '',
    displayName: '',
    password: '',
    role: 'user',
  });
  const [creatingUser, setCreatingUser] = useState(false);

  // Sliding underline ink bar for Antd-style tabs
  const tabsBarRef = useRef(null);
  const tabBtnRefs = useRef({});
  const [inkStyle, setInkStyle] = useState({left: 0, width: 0, ready: false});

  useEffect(() => {
    if (!open) return;
    setErrorMsg('');
    setTab('account');
  }, [open]);

  useLayoutEffect(() => {
    if (!open || !auth.isAuthenticated) return undefined;
    const updateInk = () => {
      const btn = tabBtnRefs.current[tab];
      if (!btn) return;
      setInkStyle({
        left: btn.offsetLeft,
        width: btn.offsetWidth,
        ready: true,
      });
    };
    updateInk();
    const raf = window.requestAnimationFrame(updateInk);
    window.addEventListener('resize', updateInk);
    return () => {
      window.cancelAnimationFrame(raf);
      window.removeEventListener('resize', updateInk);
    };
  }, [open, auth.isAuthenticated, auth.isAdmin, tab]);

  useEffect(() => {
    if (!open || !auth.isAdmin || tab !== 'users') return;
    setUsersLoading(true);
    auth
      .listUsers()
      .then((data) => setUsersList(data.users || []))
      .catch((err) => {
        showToast?.(err.message);
        auth.handleAuthError(err);
      })
      .finally(() => setUsersLoading(false));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, auth.isAdmin, tab]);

  const handleLoginSubmit = async (e) => {
    e.preventDefault();
    setErrorMsg('');
    const u = username.trim().toLowerCase();
    if (!u || !password) {
      setErrorMsg('Vui lòng nhập đầy đủ tên đăng nhập và mật khẩu.');
      return;
    }
    if (!auth.isAuthConfigured) {
      setErrorMsg(
        'Chưa cấu hình VITE_AUTH_WEB_APP_URL trong file .env. Vui lòng thêm biến môi trường rồi tải lại.',
      );
      return;
    }

    try {
      await auth.login({
        username: u,
        password,
      });
      setPassword('');
      onClose?.();
    } catch (err) {
      setErrorMsg(err?.message || 'Đăng nhập thất bại.');
    }
  };

  const handleChangePassword = async (e) => {
    e.preventDefault();
    if (!oldPassword || newPassword.length < 6) {
      showToast?.('Mật khẩu mới cần ít nhất 6 ký tự.');
      return;
    }
    if (newPassword !== confirmPassword) {
      showToast?.('Xác nhận mật khẩu mới chưa khớp.');
      return;
    }
    setPwdSaving(true);
    try {
      await auth.changePassword({oldPassword, newPassword});
      setOldPassword('');
      setNewPassword('');
      setConfirmPassword('');
      showToast?.('Đã đổi mật khẩu thành công.');
    } catch (err) {
      showToast?.(err.message);
      auth.handleAuthError(err);
    } finally {
      setPwdSaving(false);
    }
  };

  const handleCreateUser = async (e) => {
    e.preventDefault();
    const u = newUserForm.username.trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,32}$/.test(u)) {
      showToast?.('Username gồm 3–32 ký tự (chữ thường, số, dấu . _ -).');
      return;
    }
    if (newUserForm.password.length < 6) {
      showToast?.('Mật khẩu phải ít nhất 6 ký tự.');
      return;
    }
    setCreatingUser(true);
    try {
      const data = await auth.createUser({
        username: u,
        displayName: newUserForm.displayName.trim() || u,
        password: newUserForm.password,
        role: newUserForm.role,
      });
      setUsersList((prev) => [...prev, data.user]);
      setNewUserForm({username: '', displayName: '', password: '', role: 'user'});
      showToast?.(`Đã tạo tài khoản "${data.user.username}".`);
    } catch (err) {
      showToast?.(err.message);
      auth.handleAuthError(err);
    } finally {
      setCreatingUser(false);
    }
  };

  const handleToggleUserStatus = async (targetUser) => {
    if (togglingUsername) return;
    const isDisabling = targetUser.status === 'active';
    const nextStatus = isDisabling ? 'disabled' : 'active';
    const ok = await confirm({
      title: isDisabling
        ? `Khóa tài khoản "${targetUser.username}"?`
        : `Mở khóa tài khoản "${targetUser.username}"?`,
      message: isDisabling
        ? 'Tài khoản này sẽ không thể đăng nhập hoặc thực hiện thao tác quản trị cho đến khi được mở khóa.'
        : 'Tài khoản này sẽ được phép đăng nhập và hoạt động trở lại.',
      variant: isDisabling ? 'danger' : 'warning',
      confirmText: isDisabling ? 'Khóa tài khoản' : 'Mở khóa',
      cancelText: 'Hủy',
    });
    if (!ok) return;
    setTogglingUsername(targetUser.username);
    try {
      await auth.updateUserStatus({
        username: targetUser.username,
        status: nextStatus,
      });
      setUsersList((prev) =>
        prev.map((u) =>
          u.username === targetUser.username ? {...u, status: nextStatus} : u,
        ),
      );
      showToast?.(
        `${nextStatus === 'active' ? 'Đã kích hoạt' : 'Đã vô hiệu hóa'} tài khoản "${targetUser.username}".`,
      );
    } catch (err) {
      showToast?.(err.message);
      auth.handleAuthError(err);
    } finally {
      setTogglingUsername('');
    }
  };

  if (!auth.isAuthenticated) {
    return (
      <Modal
        id="auth-login-modal"
        open={open}
        title="Đăng nhập hệ thống"
        boxClassName="auth-login-modal-box"
        onClose={onClose}
        footer={
          <>
            <button type="button" className="btn auth-login-btn" onClick={onClose}>
              Đóng
            </button>
            <button
              type="submit"
              form="auth-login-form"
              className="btn btn-primary auth-login-btn auth-login-submit"
              disabled={auth.isLoggingIn}
            >
              {auth.isLoggingIn ? (
                <Loader2 size={16} className="op-spin" />
              ) : (
                <LogIn size={16} />
              )}
              {auth.isLoggingIn ? 'Đang đăng nhập...' : 'Đăng nhập'}
            </button>
          </>
        }
      >
        <form
          id="auth-login-form"
          className="auth-form auth-login-form"
          onSubmit={handleLoginSubmit}
        >
          <div className="auth-info-banner auth-login-banner">
            <span className="auth-login-banner-icon" aria-hidden="true">
              <ShieldCheck size={18} />
            </span>
            <span>
              Tài khoản <strong>Admin</strong> được thêm/sửa/xóa dữ liệu trên{' '}
              <strong>Order Packing</strong> &amp; <strong>Master A1</strong>.
              Người chưa đăng nhập vẫn tạo Order Packing từ <strong>file DC</strong>{' '}
              và tùy chỉnh mapping cột bình thường.
            </span>
          </div>

          {errorMsg && <div className="auth-error-box">{errorMsg}</div>}

          <div className="op-form-field auth-login-field">
            <label className="op-form-label" htmlFor="auth-username">
              Tên đăng nhập
            </label>
            <div className="auth-input-wrap">
              <User size={16} className="auth-input-icon" aria-hidden="true" />
              <input
                id="auth-username"
                type="text"
                className="op-form-input auth-input-lg"
                placeholder="VD: V1584553"
                autoComplete="username"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
              />
            </div>
          </div>

          <div className="op-form-field auth-login-field">
            <label className="op-form-label" htmlFor="auth-password">
              Mật khẩu
            </label>
            <div className="auth-input-wrap auth-pwd-wrap">
              <Lock size={16} className="auth-input-icon" aria-hidden="true" />
              <input
                id="auth-password"
                type={showPwd ? 'text' : 'password'}
                className="op-form-input auth-input-lg"
                placeholder="Nhập mật khẩu"
                autoComplete="current-password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
              />
              <button
                type="button"
                className="auth-pwd-toggle"
                aria-label={showPwd ? 'Ẩn mật khẩu' : 'Hiện mật khẩu'}
                onClick={() => setShowPwd((v) => !v)}
              >
                {showPwd ? <EyeOff size={17} /> : <Eye size={17} />}
              </button>
            </div>
          </div>
        </form>
      </Modal>
    );
  }

  return (
    <Modal
      id="auth-account-modal"
      open={open}
      title="Tài khoản & Phiên đăng nhập"
      boxClassName="auth-account-modal-box"
      onClose={onClose}
      footer={
        <>
          <button
            type="button"
            className="btn auth-logout-btn"
            style={{marginRight: 'auto'}}
            onClick={() => {
              auth.logout('Đã đăng xuất.');
              onClose?.();
            }}
          >
            <LogOut size={15} />
            Đăng xuất
          </button>
          <button type="button" className="btn" onClick={onClose}>
            Đóng
          </button>
        </>
      }
    >
      <div
        ref={tabsBarRef}
        className="auth-tabs"
        role="tablist"
        aria-label="Cài đặt tài khoản"
      >
        <button
          ref={(el) => {
            tabBtnRefs.current.account = el;
          }}
          id="auth-tab-account"
          type="button"
          role="tab"
          aria-selected={tab === 'account'}
          aria-controls="auth-tabpanel-account"
          className={`auth-tab${tab === 'account' ? ' is-active' : ''}`}
          onClick={() => setTab('account')}
        >
          <ShieldCheck size={14} />
          Phiên hiện tại
        </button>
        <button
          ref={(el) => {
            tabBtnRefs.current.password = el;
          }}
          id="auth-tab-password"
          type="button"
          role="tab"
          aria-selected={tab === 'password'}
          aria-controls="auth-tabpanel-password"
          className={`auth-tab${tab === 'password' ? ' is-active' : ''}`}
          onClick={() => setTab('password')}
        >
          <KeyRound size={14} />
          Đổi mật khẩu
        </button>
        {auth.isAdmin && (
          <button
            ref={(el) => {
              tabBtnRefs.current.users = el;
            }}
            id="auth-tab-users"
            type="button"
            role="tab"
            aria-selected={tab === 'users'}
            aria-controls="auth-tabpanel-users"
            className={`auth-tab${tab === 'users' ? ' is-active' : ''}`}
            onClick={() => setTab('users')}
          >
            <Users size={14} />
            Quản lý tài khoản
          </button>
        )}
        <span
          className={`auth-tabs-ink-bar${inkStyle.ready ? ' is-ready' : ''}`}
          style={{
            transform: `translateX(${inkStyle.left}px)`,
            width: `${inkStyle.width}px`,
          }}
          aria-hidden="true"
        />
      </div>

      <div
        key={tab}
        id={`auth-tabpanel-${tab}`}
        role="tabpanel"
        aria-labelledby={`auth-tab-${tab}`}
        className="auth-tab-panel"
      >
        {tab === 'account' && (
          <div className="auth-profile-card">
            <div className="auth-profile-row">
              <span>Tên hiển thị</span>
              <strong>{auth.user?.displayName}</strong>
            </div>
            <div className="auth-profile-row">
              <span>Username</span>
              <code>{auth.user?.username}</code>
            </div>
            <div className="auth-profile-row">
              <span>Quyền hạn</span>
              <span
                className={`op-badge ${auth.isAdmin ? 'op-badge-full' : 'op-badge-info'}`}
              >
                {auth.isAdmin ? 'Admin (Toàn quyền chỉnh sửa)' : 'User (Chỉ tạo từ file DC)'}
              </span>
            </div>
            <div className="auth-profile-row">
              <span>Token JWT còn lại</span>
              <span
                className={`auth-timer-pill${auth.remainingSec <= 120 ? ' is-warn' : ''}`}
              >
                <Clock size={12} />
                {formatRemainingTime(auth.remainingSec)}
              </span>
            </div>
          </div>
        )}

        {tab === 'password' && (
          <form className="auth-form auth-pwd-panel" onSubmit={handleChangePassword}>
            <div className="op-form-field">
              <label className="op-form-label">Mật khẩu hiện tại</label>
              <input
                type="password"
                className="op-form-input"
                value={oldPassword}
                onChange={(e) => setOldPassword(e.target.value)}
              />
            </div>
            <div className="op-form-field">
              <label className="op-form-label">Mật khẩu mới (≥ 6 ký tự)</label>
              <input
                type="password"
                className="op-form-input"
                value={newPassword}
                onChange={(e) => setNewPassword(e.target.value)}
              />
            </div>
            <div className="op-form-field">
              <label className="op-form-label">Nhập lại mật khẩu mới</label>
              <input
                type="password"
                className="op-form-input"
                value={confirmPassword}
                onChange={(e) => setConfirmPassword(e.target.value)}
              />
            </div>
            <div style={{display: 'flex', justifyContent: 'flex-end'}}>
              <button type="submit" className="btn btn-primary btn-sm" disabled={pwdSaving}>
                {pwdSaving && <Loader2 size={14} className="op-spin" />}
                Cập nhật mật khẩu
              </button>
            </div>
          </form>
        )}

        {tab === 'users' && auth.isAdmin && (
          <div className="auth-users-wrap">
            <form className="auth-create-user-form" onSubmit={handleCreateUser}>
              <input
                type="text"
                className="op-form-input"
                placeholder="username"
                value={newUserForm.username}
                onChange={(e) =>
                  setNewUserForm((f) => ({...f, username: e.target.value}))
                }
              />
              <input
                type="text"
                className="op-form-input"
                placeholder="Tên hiển thị"
                value={newUserForm.displayName}
                onChange={(e) =>
                  setNewUserForm((f) => ({...f, displayName: e.target.value}))
                }
              />
              <input
                type="password"
                className="op-form-input"
                placeholder="Mật khẩu (≥6)"
                value={newUserForm.password}
                onChange={(e) =>
                  setNewUserForm((f) => ({...f, password: e.target.value}))
                }
              />
              <Select
                value={newUserForm.role}
                options={ROLE_OPTIONS}
                searchable={false}
                menuMinWidth={150}
                ariaLabel="Quyền tài khoản"
                onChange={(role) => setNewUserForm((f) => ({...f, role}))}
              />
              <button type="submit" className="btn btn-primary btn-sm" disabled={creatingUser}>
                <UserPlus size={14} />
                Thêm
              </button>
            </form>

            {usersLoading ? (
              <div style={{padding: 20, textAlign: 'center'}}>
                <Loader2 size={18} className="op-spin" />
              </div>
            ) : (
              <div className="op-dc-map-table-wrap">
                <table className="op-dc-map-table">
                  <thead>
                    <tr>
                      <th>Username</th>
                      <th>Tên hiển thị</th>
                      <th>Quyền</th>
                      <th>Trạng thái</th>
                      <th style={{textAlign: 'center'}}>Thao tác</th>
                    </tr>
                  </thead>
                  <tbody>
                    {usersList.map((u) => (
                      <tr key={u.userId || u.username}>
                        <td>
                          <code>{u.username}</code>
                        </td>
                        <td>{u.displayName}</td>
                        <td>
                          <span
                            className={`op-badge ${
                              u.role === 'super_admin' || u.role === 'admin'
                                ? 'op-badge-full'
                                : 'op-badge-info'
                            }`}
                          >
                            {u.role === 'super_admin' ? 'super_admin' : u.role}
                          </span>
                        </td>
                        <td>
                          <span
                            className={`op-badge ${u.status === 'active' ? 'op-badge-full' : 'op-badge-error'}`}
                          >
                            {u.status === 'active' ? 'Hoạt động' : 'Đã khóa'}
                          </span>
                        </td>
                        <td style={{textAlign: 'center'}}>
                          {u.username !== auth.user?.username &&
                          (u.role !== 'super_admin' || auth.isSuperAdmin) ? (
                            <button
                              type="button"
                              className="btn btn-sm"
                              disabled={togglingUsername === u.username}
                              onClick={() => handleToggleUserStatus(u)}
                            >
                              {togglingUsername === u.username
                                ? '...'
                                : u.status === 'active'
                                  ? 'Khóa'
                                  : 'Mở khóa'}
                            </button>
                          ) : (
                            <span style={{fontSize: 11, color: 'var(--text-muted)'}}>
                              {u.username === auth.user?.username
                                ? 'Đang dùng'
                                : 'Được bảo vệ'}
                            </span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </div>
    </Modal>
  );
}
