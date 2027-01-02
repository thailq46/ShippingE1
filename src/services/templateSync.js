import {
  REQUEST_TIMEOUT_MS,
  fetchWithTimeout,
  isTimeoutError,
} from '../utils/fetchWithTimeout';

function normalizeWebAppUrl(url) {
  const trimmed = String(url || '').trim();
  if (!trimmed) {
    throw new Error('Chưa nhập Web App URL của Google Apps Script.');
  }
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new Error('Web App URL không đúng định dạng URL hợp lệ.');
  }
  if (!/^https?:$/i.test(parsed.protocol)) {
    throw new Error('Web App URL phải bắt đầu bằng https://');
  }
  return trimmed;
}

function mapErrorCode(errorText) {
  const code = String(errorText || '');
  if (code.includes('FORBIDDEN_ADMIN_ONLY')) {
    return 'Chỉ tài khoản Admin mới có quyền xóa mẫu biên bản.';
  }
  if (code.includes('AUTH_REQUIRED')) {
    return 'Vui lòng đăng nhập bằng tài khoản Admin để thực hiện thao tác này.';
  }
  if (code.includes('TOKEN_EXPIRED')) {
    return 'Phiên đăng nhập Admin đã hết hạn (10 phút). Vui lòng đăng nhập lại.';
  }
  if (code.includes('TOKEN_INVALID')) {
    return 'Phiên đăng nhập không hợp lệ. Vui lòng đăng nhập lại.';
  }
  if (code.includes('USER_DISABLED_OR_NOT_FOUND')) {
    return 'Tài khoản Admin đã bị khóa hoặc không tồn tại.';
  }
  if (code.includes('UNAUTHORIZED')) {
    return 'Sai API Key hoặc Script Properties chưa khớp apiKey.';
  }
  if (code.includes('MISSING_')) {
    return `Thiếu dữ liệu bắt buộc gửi lên server (${code}).`;
  }
  if (code.includes('FAMILY_NOT_FOUND')) {
    return 'Không tìm thấy hãng tương ứng trên Google Sheets.';
  }
  if (code.includes('CANNOT_DELETE_LAST_VERSION')) {
    return 'Không thể xóa phiên bản duy nhất còn lại của mẫu biên bản.';
  }
  if (code.includes('VERSION_NOT_FOUND')) {
    return 'Không tìm thấy phiên bản tương ứng của hãng trên Google Sheets.';
  }
  if (code.includes('SCHEMA_TOO_LARGE')) {
    return 'Mẫu biên bản quá lớn (> 50.000 ký tự/ô của Google Sheets).';
  }
  return code || 'Lỗi không xác định từ Apps Script.';
}

export function arrayBufferToBase64(buffer) {
  if (!buffer) return '';
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return window.btoa(binary);
}

async function getRequest(webAppUrl, apiKey, action) {
  const base = normalizeWebAppUrl(webAppUrl);
  const url = new URL(base);
  url.searchParams.set('action', action);
  if (apiKey && String(apiKey).trim()) {
    url.searchParams.set('apiKey', String(apiKey).trim());
  }

  let response;
  try {
    response = await fetchWithTimeout(
      url.toString(),
      {
        method: 'GET',
        redirect: 'follow',
      },
      {
        timeoutMs: REQUEST_TIMEOUT_MS,
        timeoutMessage:
          'Quá thời gian chờ (60 giây) khi tải mẫu biên bản. Yêu cầu đã bị hủy, vui lòng thử lại.',
      },
    );
  } catch (err) {
    if (isTimeoutError(err)) throw err;
    throw new Error(
      'Không kết nối được tới Google Apps Script (kiểm tra mạng, URL hoặc tường lửa chặn redirect).',
    );
  }

  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: Không thể truy cập Web App.`);
  }

  let json;
  try {
    json = await response.json();
  } catch {
    throw new Error(
      'Phản hồi không phải JSON hợp lệ — kiểm tra quyền triển khai "Anyone" trên Apps Script.',
    );
  }

  if (!json.ok) {
    throw new Error(mapErrorCode(json.error));
  }
  return json.data;
}

async function postRequest(webAppUrl, apiKey, payload) {
  const base = normalizeWebAppUrl(webAppUrl);
  const body = {
    ...payload,
    ...(apiKey && String(apiKey).trim() ? {apiKey: String(apiKey).trim()} : {}),
  };

  let response;
  try {
    // Use text/plain to avoid CORS preflight OPTIONS request on Google Apps Script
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
          'Quá thời gian chờ (60 giây) khi đồng bộ mẫu biên bản. Yêu cầu đã bị hủy, vui lòng thử lại.',
      },
    );
  } catch (err) {
    if (isTimeoutError(err)) throw err;
    throw new Error(
      'Không gửi được dữ liệu lên Google Apps Script (kiểm tra mạng, URL hoặc tường lửa).',
    );
  }

  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: Gửi dữ liệu thất bại.`);
  }

  let json;
  try {
    json = await response.json();
  } catch {
    throw new Error(
      'Phản hồi POST không phải JSON — kiểm tra lại Code.gs và quyền "Anyone".',
    );
  }

  if (!json.ok) {
    throw new Error(mapErrorCode(json.error));
  }
  return json.data;
}

export function ping(webAppUrl, apiKey) {
  return getRequest(webAppUrl, apiKey, 'ping');
}

export function getMeta(webAppUrl, apiKey) {
  return getRequest(webAppUrl, apiKey, 'getMeta');
}

export function listAll(webAppUrl, apiKey) {
  return getRequest(webAppUrl, apiKey, 'listAll');
}

export function seedDefaults(webAppUrl, apiKey, families, versions) {
  return postRequest(webAppUrl, apiKey, {
    action: 'seedDefaults',
    families,
    versions: versions.map(({rawFile: _omit, ...rest}) => rest),
  });
}

export function createVersion(webAppUrl, apiKey, payload) {
  const {rawFile, ...rest} = payload;
  const body = {
    action: 'createVersion',
    ...rest,
  };
  if (rawFile?.buffer) {
    body.rawFileBase64 = arrayBufferToBase64(rawFile.buffer);
    body.rawFileName = rawFile.fileName;
    body.rawFileMimeType = rawFile.mimeType;
  }
  return postRequest(webAppUrl, apiKey, body);
}

export function setActiveVersion(webAppUrl, apiKey, familyId, activeVersionId) {
  return postRequest(webAppUrl, apiKey, {
    action: 'setActiveVersion',
    familyId,
    activeVersionId,
  });
}

export function deleteFamily(webAppUrl, apiKey, familyId, token = '') {
  const trimmedToken = String(token || '').trim();
  return postRequest(webAppUrl, apiKey, {
    action: 'deleteFamily',
    familyId,
    ...(trimmedToken ? {token: trimmedToken} : {}),
  });
}

export function deleteVersion(
  webAppUrl,
  apiKey,
  familyId,
  versionId,
  token = '',
) {
  const trimmedToken = String(token || '').trim();
  return postRequest(webAppUrl, apiKey, {
    action: 'deleteVersion',
    familyId,
    versionId,
    ...(trimmedToken ? {token: trimmedToken} : {}),
  });
}
