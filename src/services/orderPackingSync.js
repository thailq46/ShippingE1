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
  if (code.includes('UNAUTHORIZED')) {
    return 'Sai API Key hoặc chưa khớp với API_KEY trong Script Properties.';
  }
  if (code.includes('SPREADSHEET_NOT_FOUND')) {
    return 'Không mở được file Google Sheets. Hãy kiểm tra script có gắn đúng file hoặc biến SPREADSHEET_ID.';
  }
  if (code.includes('A1_SHEET_NOT_FOUND')) {
    return `Không tìm thấy sheet Master A1 (${code.split(':').slice(1).join(':').trim()}).`;
  }
  if (code.includes('PLAN_SHEET_NOT_FOUND')) {
    return `Không tìm thấy sheet Plan ship (${code.split(':').slice(1).join(':').trim()}).`;
  }
  if (code.includes('NO_ROWS_TO_APPEND')) {
    return 'Không có dòng dữ liệu nào để ghi xuống Google Sheets.';
  }
  if (code.includes('LOCK_BUSY')) {
    return 'Hệ thống đang bận xử lý yêu cầu từ người dùng khác. Vui lòng thử bấm lưu lại sau vài giây.';
  }
  if (code.includes('INVALID_ROW_DATA')) {
    return code.split(':').slice(1).join(':').trim() || 'Dữ liệu dòng không hợp lệ.';
  }
  if (code.includes('JWT_SECRET_NOT_CONFIGURED')) {
    return 'Chưa cấu hình JWT_SECRET trong Script Properties của OrderPacking.gs.';
  }
  if (code.includes('TOKEN_EXPIRED')) {
    return 'Phiên đăng nhập đã hết hạn (10 phút). Vui lòng đăng nhập lại.';
  }
  if (code.includes('TOKEN_INVALID')) {
    return 'Token đăng nhập không hợp lệ. Vui lòng đăng nhập lại.';
  }
  if (code.includes('AUTH_REQUIRED')) {
    return 'Vui lòng đăng nhập tài khoản Admin để thực hiện thao tác này.';
  }
  if (code.includes('FORBIDDEN_ADMIN_ONLY')) {
    return 'Tài khoản của bạn không có quyền Admin để chỉnh sửa dữ liệu.';
  }
  if (code.includes('UNKNOWN_POST_ACTION')) {
    return 'File OrderPacking.gs trên Apps Script chưa được cập nhật bản mới (thiếu appendOrderPacking / saveColumnMapping). Hãy copy lại apps-script/OrderPacking.gs và Deploy → New version.';
  }
  return code || 'Lỗi không xác định từ Google Apps Script.';
}

async function getOrderPackingRequest(config, action, extraParams = {}) {
  const base = normalizeWebAppUrl(config?.webAppUrl);
  const url = new URL(base);
  url.searchParams.set('action', action);

  const apiKey = String(config?.apiKey || '').trim();
  if (apiKey) url.searchParams.set('apiKey', apiKey);

  const a1Sheet = String(config?.a1SheetName || 'A1').trim();
  const planSheet = String(config?.planSheetName || 'Plan ship').trim();
  if (a1Sheet) url.searchParams.set('a1Sheet', a1Sheet);
  if (planSheet) url.searchParams.set('planSheet', planSheet);

  Object.entries(extraParams).forEach(([k, v]) => {
    if (v !== undefined && v !== null) {
      url.searchParams.set(k, String(v));
    }
  });

  let response;
  try {
    response = await fetch(url.toString(), {
      method: 'GET',
      redirect: 'follow',
    });
  } catch {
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
      'Phản hồi không phải JSON hợp lệ — kiểm tra Deploy → Who has access: "Anyone" trên Apps Script.',
    );
  }

  if (!json.ok) {
    throw new Error(mapErrorCode(json.error));
  }

  return json.data;
}

export function pingOrderPackingSheet(config) {
  return getOrderPackingRequest(config, 'ping');
}

export function fetchOrderPackingSheet(
  config,
  { wantA1 = true, wantPlan = true } = {},
) {
  return getOrderPackingRequest(config, 'load', {
    wantA1: wantA1 ? '1' : '0',
    wantPlan: wantPlan ? '1' : '0',
  });
}

export function fetchOrderPackingColumnMapping(config) {
  return getOrderPackingRequest(config, 'getColumnMapping');
}

export async function saveOrderPackingColumnMapping(
  config,
  columnMapping,
  authToken = '',
) {
  const base = normalizeWebAppUrl(config?.webAppUrl);
  const apiKey = String(config?.apiKey || '').trim();
  const payload = {
    action: 'saveColumnMapping',
    columnMapping,
    ...(authToken ? { authToken } : {}),
    ...(apiKey ? { apiKey } : {}),
  };

  let response;
  try {
    response = await fetch(base, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload),
      redirect: 'follow',
    });
  } catch {
    throw new Error(
      'Không gửi được cấu hình mapping lên Google Apps Script (kiểm tra mạng, URL hoặc tường lửa).',
    );
  }

  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: Lưu cấu hình mapping thất bại.`);
  }

  let json;
  try {
    json = await response.json();
  } catch {
    throw new Error(
      'Phản hồi POST không phải JSON — hãy kiểm tra bạn đã dán OrderPacking.gs mới và Deploy → New version (Who has access: "Anyone").',
    );
  }

  if (!json.ok) {
    throw new Error(mapErrorCode(json.error));
  }

  return json.data;
}

export async function appendOrderPackingToSheet(
  config,
  {
    planRows = [],
    pkRows = [],
    pkSheetName = 'Check sheet PK',
    columnMapping = null,
    source = 'manual',
    authToken = '',
  } = {},
) {
  const base = normalizeWebAppUrl(config?.webAppUrl);
  const apiKey = String(config?.apiKey || '').trim();
  const payload = {
    action: 'appendOrderPacking',
    planSheetName: String(config?.planSheetName || 'Plan ship').trim(),
    pkSheetName,
    planRows,
    pkRows,
    source,
    ...(authToken ? { authToken } : {}),
    ...(columnMapping ? { columnMapping } : {}),
    ...(apiKey ? { apiKey } : {}),
  };

  let response;
  try {
    // Dùng text/plain để tránh CORS preflight OPTIONS trên Google Apps Script
    response = await fetch(base, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload),
      redirect: 'follow',
    });
  } catch {
    throw new Error(
      'Không gửi được dữ liệu lên Google Apps Script (kiểm tra mạng, URL hoặc tường lửa).',
    );
  }

  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: Ghi dữ liệu thất bại.`);
  }

  let json;
  try {
    json = await response.json();
  } catch {
    throw new Error(
      'Phản hồi POST không phải JSON — hãy kiểm tra bạn đã dán OrderPacking.gs mới và Deploy → New version (Who has access: "Anyone").',
    );
  }

  if (!json.ok) {
    throw new Error(mapErrorCode(json.error));
  }

  return json.data;
}
