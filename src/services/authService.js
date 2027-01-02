import {
  REQUEST_TIMEOUT_MS,
  fetchWithTimeout,
  isTimeoutError,
} from '../utils/fetchWithTimeout';

function normalizeUrl(url) {
  const trimmed = String(url || '').trim();
  if (!trimmed) {
    throw new Error('Chưa cấu hình Web App URL của Code.gs (DB User / Auth).');
  }
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error('Auth Web App URL không đúng định dạng URL hợp lệ.');
  }
  if (!/^https?:$/i.test(parsed.protocol)) {
    throw new Error('Auth Web App URL phải bắt đầu bằng https://');
  }
  return trimmed;
}

export function mapAuthError(errorText) {
  const code = String(errorText || '');
  if (code.includes('UNAUTHORIZED') && !code.includes('FORBIDDEN')) {
    return 'Sai API Key của Code.gs.';
  }
  if (code.includes('MISSING_CREDENTIALS')) {
    return 'Vui lòng nhập đầy đủ tên đăng nhập và mật khẩu.';
  }
  if (code.includes('TOO_MANY_ATTEMPTS')) {
    return 'Đăng nhập sai quá 5 lần liên tiếp. Tài khoản tạm khóa 10 phút.';
  }
  if (code.includes('INVALID_CREDENTIALS')) {
    return 'Sai tên đăng nhập hoặc mật khẩu.';
  }
  if (code.includes('USER_DISABLED')) {
    return 'Tài khoản này đã bị vô hiệu hóa.';
  }
  if (code.includes('TOKEN_EXPIRED')) {
    return 'Phiên đăng nhập đã hết hạn (10 phút). Vui lòng đăng nhập lại.';
  }
  if (code.includes('TOKEN_INVALID')) {
    return 'Token đăng nhập không hợp lệ. Vui lòng đăng nhập lại.';
  }
  if (code.includes('AUTH_REQUIRED')) {
    return 'Bạn cần đăng nhập tài khoản Admin để thực hiện thao tác này.';
  }
  if (code.includes('FORBIDDEN_SUPER_ADMIN_ONLY')) {
    return 'Chỉ tài khoản Super Admin (chủ hệ thống) mới có quyền thực hiện thao tác này.';
  }
  if (code.includes('FORBIDDEN_ADMIN_ONLY')) {
    return 'Tài khoản của bạn không có quyền Admin để chỉnh sửa dữ liệu.';
  }
  if (code.includes('JWT_SECRET_NOT_CONFIGURED')) {
    return 'Chưa cấu hình JWT_SECRET trong Script Properties của OrderPacking.gs.';
  }
  if (code.includes('WRONG_OLD_PASSWORD')) {
    return 'Mật khẩu hiện tại không chính xác.';
  }
  if (code.includes('INVALID_NEW_PASSWORD')) {
    return 'Mật khẩu mới phải có ít nhất 6 ký tự.';
  }
  if (code.includes('INVALID_USERNAME')) {
    return 'Tên đăng nhập gồm 3–32 ký tự (chữ thường, số, dấu . _ -).';
  }
  if (code.includes('USERNAME_EXISTS')) {
    return 'Tên đăng nhập này đã tồn tại.';
  }
  if (code.includes('CANNOT_DISABLE_SELF')) {
    return 'Không thể tự vô hiệu hóa tài khoản đang đăng nhập.';
  }
  if (code.includes('UNKNOWN_POST_ACTION') || code.includes('UNKNOWN_GET_ACTION')) {
    return 'File Code.gs trên Apps Script chưa cập nhật bản JWT Auth mới. Hãy dán lại apps-script/Code.gs và Deploy → New version.';
  }
  return code || 'Lỗi xác thực không xác định.';
}

export function isAuthErrorCode(errorText) {
  const code = String(errorText || '');
  return (
    code.includes('TOKEN_EXPIRED') ||
    code.includes('TOKEN_INVALID') ||
    code.includes('AUTH_REQUIRED') ||
    code.includes('FORBIDDEN_SUPER_ADMIN_ONLY') ||
    code.includes('FORBIDDEN_ADMIN_ONLY') ||
    code.includes('USER_DISABLED_OR_NOT_FOUND')
  );
}

/**
 * Giải mã payload JWT ở client CHỈ để đọc thời gian hết hạn (exp) hiển thị đếm ngược.
 * Việc xác thực chữ ký luôn do Apps Script backend thực hiện!
 */
export function decodeJwtPayload(token) {
  try {
    const parts = String(token || '').split('.');
    if (parts.length !== 3) return null;
    let b64 = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    while (b64.length % 4 !== 0) b64 += '=';
    const jsonStr = decodeURIComponent(
      atob(b64)
        .split('')
        .map((c) => '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2))
        .join(''),
    );
    return JSON.parse(jsonStr);
  } catch {
    return null;
  }
}

async function authGet(config, action, params = {}) {
  const base = normalizeUrl(config?.webAppUrl);
  const url = new URL(base);
  url.searchParams.set('action', action);
  const apiKey = String(config?.apiKey || '').trim();
  if (apiKey) url.searchParams.set('apiKey', apiKey);
  Object.entries(params).forEach(([k, v]) => {
    if (v !== undefined && v !== null) url.searchParams.set(k, String(v));
  });

  let response;
  try {
    response = await fetchWithTimeout(
      url.toString(),
      {method: 'GET', redirect: 'follow'},
      {
        timeoutMs: REQUEST_TIMEOUT_MS,
        timeoutMessage:
          'Quá thời gian chờ (60 giây) khi kết nối server Auth. Yêu cầu đã bị hủy, vui lòng thử lại.',
      },
    );
  } catch (err) {
    if (isTimeoutError(err)) throw err;
    throw new Error('Không kết nối được tới server Auth (Code.gs).');
  }
  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: Không thể truy cập Auth Web App.`);
  }
  let json;
  try {
    json = await response.json();
  } catch {
    throw new Error('Phản hồi Auth không phải JSON hợp lệ — kiểm tra quyền Deploy "Anyone".');
  }
  if (!json.ok) {
    const err = new Error(mapAuthError(json.error));
    err.code = json.error;
    throw err;
  }
  return json.data;
}

async function authPost(config, payload) {
  const base = normalizeUrl(config?.webAppUrl);
  const apiKey = String(config?.apiKey || '').trim();
  const body = {
    ...payload,
    ...(apiKey ? {apiKey} : {}),
  };

  let response;
  try {
    response = await fetchWithTimeout(
      base,
      {
        method: 'POST',
        headers: {'Content-Type': 'text/plain;charset=utf-8'},
        body: JSON.stringify(body),
        redirect: 'follow',
      },
      {
        timeoutMs: REQUEST_TIMEOUT_MS,
        timeoutMessage:
          'Quá thời gian chờ (60 giây) khi gửi yêu cầu đăng nhập/cập nhật tài khoản. Yêu cầu đã bị hủy, vui lòng thử lại.',
      },
    );
  } catch (err) {
    if (isTimeoutError(err)) throw err;
    throw new Error('Không gửi được yêu cầu đăng nhập tới Auth Web App.');
  }
  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: Lỗi kết nối Auth Web App.`);
  }
  let json;
  try {
    json = await response.json();
  } catch {
    throw new Error('Phản hồi POST Auth không phải JSON — hãy kiểm tra bản deploy Code.gs mới.');
  }
  if (!json.ok) {
    const err = new Error(mapAuthError(json.error));
    err.code = json.error;
    throw err;
  }
  return json.data;
}

export function loginRequest(config, {username, password}) {
  return authPost(config, {
    action: 'login',
    username: String(username || '').trim().toLowerCase(),
    password: String(password || ''),
  });
}

export function verifyTokenRequest(config, token) {
  return authGet(config, 'verifyToken', {token});
}

export function changePasswordRequest(config, token, {oldPassword, newPassword}) {
  return authPost(config, {
    action: 'changePassword',
    token,
    oldPassword,
    newPassword,
  });
}

export function listUsersRequest(config, token) {
  return authGet(config, 'listUsers', {token});
}

export function createUserRequest(config, token, {username, password, displayName, role}) {
  return authPost(config, {
    action: 'createUser',
    token,
    username,
    password,
    displayName,
    role,
  });
}

export function updateUserStatusRequest(config, token, {username, status}) {
  return authPost(config, {
    action: 'updateUserStatus',
    token,
    username,
    status,
  });
}

export function getAppConfigRequest(config) {
  return authGet(config, 'getAppConfig');
}

export function saveAppConfigRequest(config, token, payload) {
  return authPost(config, {
    action: 'saveAppConfig',
    token,
    ...payload,
  });
}
