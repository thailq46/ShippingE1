import {useCallback, useEffect, useState} from 'react';
import {
  DEFAULT_AUTH_CONFIG,
  getRoleLabel,
  isAdminRole,
  isSuperAdminRole,
} from '../config/appConfig';
import {STORAGE_KEYS} from '../constants/storageKeys';
import {
  changePasswordRequest,
  createUserRequest,
  decodeJwtPayload,
  getAppConfigRequest,
  isAuthErrorCode,
  listUsersRequest,
  loginRequest,
  saveAppConfigRequest,
  updateUserStatusRequest,
  verifyTokenRequest,
} from '../services/authService';

function safeLoadJson(key, fallback) {
  try {
    const raw = window.localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch {
    return fallback;
  }
}

function safeSaveJson(key, value) {
  try {
    window.localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // ignore storage errors
  }
}

function safeRemove(key) {
  try {
    window.localStorage.removeItem(key);
  } catch {
    // ignore storage errors
  }
}

function loadInitialAuthConfig() {
  const tplSync = safeLoadJson(STORAGE_KEYS.TEMPLATE_SYNC_CONFIG, {}) || {};
  return {
    webAppUrl:
      DEFAULT_AUTH_CONFIG.webAppUrl || String(tplSync.webAppUrl || '').trim(),
    apiKey: DEFAULT_AUTH_CONFIG.apiKey || String(tplSync.apiKey || '').trim(),
  };
}

function loadInitialSession() {
  const saved = safeLoadJson(STORAGE_KEYS.AUTH_SESSION, null);
  if (!saved?.token) return null;
  const payload = decodeJwtPayload(saved.token);
  const expMs = payload?.exp ? Number(payload.exp) * 1000 : 0;
  if (!expMs || Date.now() >= expMs) {
    safeRemove(STORAGE_KEYS.AUTH_SESSION);
    return null;
  }
  return {
    token: saved.token,
    user: saved.user || {
      userId: payload.sub || '',
      username: payload.username || '',
      displayName: payload.displayName || payload.username || '',
      role: String(payload.role || 'user').toLowerCase(),
    },
    expiresAtMs: expMs,
  };
}

export function useAuth(showToast) {
  const [authConfig] = useState(() => loadInitialAuthConfig());
  const [session, setSession] = useState(() => loadInitialSession());
  const [remainingSec, setRemainingSec] = useState(() => {
    const s = loadInitialSession();
    return s ? Math.max(0, Math.floor((s.expiresAtMs - Date.now()) / 1000)) : 0;
  });
  const [isLoggingIn, setIsLoggingIn] = useState(false);

  const isAuthConfigured = Boolean(String(authConfig.webAppUrl || '').trim());
  const isAuthenticated = Boolean(session?.token && remainingSec > 0);
  const user = isAuthenticated ? session.user : null;
  const isSuperAdmin = Boolean(isAuthenticated && isSuperAdminRole(user?.role));
  const isAdmin = Boolean(isAuthenticated && isAdminRole(user?.role));
  const token = isAuthenticated ? session.token : '';

  const logout = useCallback(
    (reasonMessage = '') => {
      setSession(null);
      setRemainingSec(0);
      safeRemove(STORAGE_KEYS.AUTH_SESSION);
      if (reasonMessage) {
        showToast?.(reasonMessage);
      }
    },
    [showToast],
  );

  // Đếm ngược JWT 10 phút — hết hạn là tự động đăng xuất ngay lập tức
  useEffect(() => {
    if (!session?.expiresAtMs) {
      setRemainingSec(0);
      return undefined;
    }

    const tick = () => {
      const left = Math.max(0, Math.floor((session.expiresAtMs - Date.now()) / 1000));
      setRemainingSec(left);
      if (left <= 0) {
        logout('Phiên đăng nhập đã hết hạn (10 phút). Vui lòng đăng nhập lại để chỉnh sửa.');
      }
    };

    tick();
    const timer = window.setInterval(tick, 1000);
    return () => window.clearInterval(timer);
  }, [session?.expiresAtMs, logout]);

  // Xác minh lại token với Code.gs khi mở app để đảm bảo user chưa bị khóa / secret chưa đổi
  useEffect(() => {
    if (!session?.token || !isAuthConfigured) return;
    let cancelled = false;
    verifyTokenRequest(authConfig, session.token)
      .then((data) => {
        if (cancelled) return;
        const expMs = data.expiresAt
          ? new Date(data.expiresAt).getTime()
          : session.expiresAtMs;
        setSession((prev) =>
          prev ? {...prev, user: data.user || prev.user, expiresAtMs: expMs} : prev,
        );
      })
      .catch((err) => {
        if (cancelled) return;
        if (isAuthErrorCode(err?.code || err?.message)) {
          logout(err.message || 'Phiên đăng nhập không còn hợp lệ.');
        }
      });
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const login = useCallback(
    async ({username, password}) => {
      setIsLoggingIn(true);
      try {
        const data = await loginRequest(authConfig, {username, password});
        const payload = decodeJwtPayload(data.token);
        const expMs = data.expiresAt
          ? new Date(data.expiresAt).getTime()
          : payload?.exp
            ? Number(payload.exp) * 1000
            : Date.now() + 600 * 1000;
        const nextSession = {
          token: data.token,
          user: data.user,
          expiresAtMs: expMs,
        };
        setSession(nextSession);
        setRemainingSec(Math.max(0, Math.floor((expMs - Date.now()) / 1000)));
        safeSaveJson(STORAGE_KEYS.AUTH_SESSION, nextSession);
        showToast?.(
          `Đăng nhập thành công: ${data.user.displayName} (${getRoleLabel(data.user.role)}) · Hết hạn sau 10 phút.`,
        );
        return true;
      } finally {
        setIsLoggingIn(false);
      }
    },
    [authConfig, showToast],
  );

  const changePassword = useCallback(
    async ({oldPassword, newPassword}) => {
      if (!token) throw new Error('Chưa đăng nhập.');
      return changePasswordRequest(authConfig, token, {oldPassword, newPassword});
    },
    [authConfig, token],
  );

  const listUsers = useCallback(async () => {
    if (!token) throw new Error('Chưa đăng nhập.');
    return listUsersRequest(authConfig, token);
  }, [authConfig, token]);

  const createUser = useCallback(
    async (payload) => {
      if (!token) throw new Error('Chưa đăng nhập.');
      return createUserRequest(authConfig, token, payload);
    },
    [authConfig, token],
  );

  const updateUserStatus = useCallback(
    async (payload) => {
      if (!token) throw new Error('Chưa đăng nhập.');
      return updateUserStatusRequest(authConfig, token, payload);
    },
    [authConfig, token],
  );

  const fetchAppConfig = useCallback(async () => {
    if (!isAuthConfigured) return null;
    return getAppConfigRequest(authConfig);
  }, [authConfig, isAuthConfigured]);

  const saveAppConfig = useCallback(
    async (payload) => {
      if (!token) throw new Error('Chưa đăng nhập Super Admin.');
      return saveAppConfigRequest(authConfig, token, payload);
    },
    [authConfig, token],
  );

  const handleAuthError = useCallback(
    (err) => {
      if (isAuthErrorCode(err?.code || err?.message)) {
        logout(err.message || 'Phiên đăng nhập đã hết hạn hoặc không đủ quyền.');
        return true;
      }
      return false;
    },
    [logout],
  );

  return {
    authConfig,
    isAuthConfigured,
    isAuthenticated,
    isAdmin,
    isSuperAdmin,
    isLoggingIn,
    token,
    user,
    remainingSec,
    login,
    logout,
    changePassword,
    listUsers,
    createUser,
    updateUserStatus,
    fetchAppConfig,
    saveAppConfig,
    handleAuthError,
  };
}
