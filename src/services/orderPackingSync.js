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
  if (code.includes('ROW_NOT_FOUND')) {
    return 'Không tìm thấy dòng tương ứng trên Google Sheets (có thể đã bị xóa hoặc đổi SKU/DN). Hãy bấm Làm mới rồi thử lại.';
  }
  if (code.includes('ROW_CONFLICT')) {
    return 'Dòng này vừa được người khác cập nhật trên Google Sheets. Vui lòng tải lại dữ liệu mới nhất trước khi sửa.';
  }
  if (code.includes('MODEL_SPREADSHEET_ACCESS_DENIED')) {
    return 'Chưa mở được file Google Sheets này. Hãy Share quyền "Editor" cho tài khoản Google chạy Web App rồi thử lại.';
  }
  if (code.includes('INVALID_SPREADSHEET_ID')) {
    return 'Đường link hoặc Spreadsheet ID không hợp lệ. Hãy copy nguyên link từ thanh địa chỉ Google Sheets.';
  }
  if (code.includes('MODEL_EXISTS')) {
    return `Model đã tồn tại (${code.split(':').slice(1).join(':').trim()}).`;
  }
  if (code.includes('MODEL_SHEET_DUPLICATE')) {
    return `File Google Sheets này đã được gắn cho model khác (${code.split(':').slice(1).join(':').trim()}).`;
  }
  if (code.includes('MODEL_NOT_FOUND')) {
    return 'Không tìm thấy Model tương ứng trong tab _Models.';
  }
  if (code.includes('INVALID_MODEL_DATA')) {
    return code.split(':').slice(1).join(':').trim() || 'Thông tin Model không hợp lệ.';
  }
  if (code.includes('SKU_EXISTS')) {
    return `Mã SKU đã tồn tại trong Master A1 (${code.split(':').slice(1).join(':').trim()}).`;
  }
  if (code.includes('SKU_NOT_FOUND')) {
    return 'Không tìm thấy SKU tương ứng trên sheet Master A1 (có thể đã bị xóa hoặc đổi tên).';
  }
  if (code.includes('INVALID_A1_DATA')) {
    return code.split(':').slice(1).join(':').trim() || 'Dữ liệu Master A1 không hợp lệ.';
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
    return 'File OrderPacking.gs trên Apps Script chưa được cập nhật bản mới. Hãy copy lại apps-script/OrderPacking.gs và Deploy → New version.';
  }
  return code || 'Lỗi không xác định từ Google Apps Script.';
}

async function getOrderPackingRequest(config, action, extraParams = {}, { signal } = {}) {
  const base = normalizeWebAppUrl(config?.webAppUrl);
  const url = new URL(base);
  url.searchParams.set('action', action);

  const apiKey = String(config?.apiKey || '').trim();
  if (apiKey) url.searchParams.set('apiKey', apiKey);

  const a1Sheet = String(config?.a1SheetName || 'A1').trim();
  const planSheet = String(config?.planSheetName || 'Plan ship').trim();
  const spreadsheetId = String(config?.spreadsheetId || '').trim();
  const modelKey = String(config?.modelKey || '').trim();
  if (a1Sheet) url.searchParams.set('a1Sheet', a1Sheet);
  if (planSheet) url.searchParams.set('planSheet', planSheet);
  if (spreadsheetId) url.searchParams.set('spreadsheetId', spreadsheetId);
  if (modelKey) url.searchParams.set('modelKey', modelKey);

  Object.entries(extraParams).forEach(([k, v]) => {
    if (v !== undefined && v !== null) {
      url.searchParams.set(k, String(v));
    }
  });

  let response;
  try {
    response = await fetchWithTimeout(
      url.toString(),
      {
        method: 'GET',
        redirect: 'follow',
        ...(signal ? { signal } : {}),
      },
      {
        timeoutMs: REQUEST_TIMEOUT_MS,
        timeoutMessage:
          'Quá thời gian chờ (60 giây) khi tải dữ liệu từ Google Sheets. Yêu cầu đã bị hủy, vui lòng thử lại.',
      },
    );
  } catch (err) {
    if (isTimeoutError(err) || err?.name === 'AbortError') throw err;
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
    const err = new Error(mapErrorCode(json.error));
    err.code = json.error;
    throw err;
  }

  return json.data;
}

async function postOrderPackingRequest(config, payload, failMessage = 'Gửi dữ liệu thất bại.') {
  const base = normalizeWebAppUrl(config?.webAppUrl);
  const apiKey = String(config?.apiKey || '').trim();
  const spreadsheetId = String(config?.spreadsheetId || '').trim();
  const modelKey = String(config?.modelKey || '').trim();
  const body = {
    ...payload,
    ...(apiKey ? { apiKey } : {}),
    ...(spreadsheetId && !payload.spreadsheetId ? { spreadsheetId } : {}),
    ...(modelKey && !payload.modelKey ? { modelKey } : {}),
  };

  let response;
  try {
    // Dùng text/plain để tránh CORS preflight OPTIONS trên Google Apps Script
    response = await fetchWithTimeout(
      base,
      {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(body),
        redirect: 'follow',
      },
      {
        timeoutMs: REQUEST_TIMEOUT_MS,
        timeoutMessage:
          'Quá thời gian chờ (60 giây) khi lưu lên Google Sheets. Yêu cầu đã bị hủy, vui lòng kiểm tra lại dữ liệu trên Google Sheets trước khi thử lại.',
      },
    );
  } catch (err) {
    if (isTimeoutError(err)) throw err;
    throw new Error(
      'Không gửi được dữ liệu lên Google Apps Script (kiểm tra mạng, URL hoặc tường lửa).',
    );
  }

  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: ${failMessage}`);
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
    const err = new Error(mapErrorCode(json.error));
    err.code = json.error;
    if (json.conflict) err.conflict = json.conflict;
    throw err;
  }

  return json.data;
}

export function pingOrderPackingSheet(config) {
  return getOrderPackingRequest(config, 'ping');
}

export function fetchOrderPackingSheet(
  config,
  { wantA1 = true, wantPlan = true, signal } = {},
) {
  return getOrderPackingRequest(
    config,
    'load',
    {
      wantA1: wantA1 ? '1' : '0',
      wantPlan: wantPlan ? '1' : '0',
    },
    { signal },
  );
}

export function fetchOrderPackingColumnMapping(config) {
  return getOrderPackingRequest(config, 'getColumnMapping');
}

export function saveOrderPackingColumnMapping(
  config,
  columnMapping,
  authToken = '',
) {
  return postOrderPackingRequest(
    config,
    {
      action: 'saveColumnMapping',
      columnMapping,
      ...(authToken ? { authToken } : {}),
    },
    'Lưu cấu hình mapping thất bại.',
  );
}

export function appendOrderPackingToSheet(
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
  return postOrderPackingRequest(
    config,
    {
      action: 'appendOrderPacking',
      planSheetName: String(config?.planSheetName || 'Plan ship').trim(),
      pkSheetName,
      planRows,
      pkRows,
      source,
      ...(authToken ? { authToken } : {}),
      ...(columnMapping ? { columnMapping } : {}),
    },
    'Ghi dữ liệu thất bại.',
  );
}

export function updateOrderPackingRowOnSheet(
  config,
  {
    originalMatch = {},
    updatedRow = {},
    pkRows = [],
    pkSheetName = 'Check sheet PK',
    columnMapping = null,
    authToken = '',
    forceOverwrite = false,
  } = {},
) {
  return postOrderPackingRequest(
    config,
    {
      action: 'updateOrderPackingRow',
      planSheetName: String(config?.planSheetName || 'Plan ship').trim(),
      pkSheetName,
      originalMatch,
      updatedRow,
      pkRows,
      forceOverwrite: Boolean(forceOverwrite),
      ...(authToken ? { authToken } : {}),
      ...(columnMapping ? { columnMapping } : {}),
    },
    'Cập nhật dữ liệu thất bại.',
  );
}

export function upsertA1RowOnSheet(
  config,
  {
    mode = 'create',
    originalMatch = {},
    rowData = {},
    authToken = '',
    forceOverwrite = false,
  } = {},
) {
  return postOrderPackingRequest(
    config,
    {
      action: 'upsertA1Row',
      a1SheetName: String(config?.a1SheetName || 'A1').trim(),
      mode,
      originalMatch,
      rowData,
      forceOverwrite: Boolean(forceOverwrite),
      ...(authToken ? { authToken } : {}),
    },
    'Lưu SKU Master A1 thất bại.',
  );
}

export function deleteA1RowOnSheet(
  config,
  { targetMatch = {}, authToken = '' } = {},
) {
  return postOrderPackingRequest(
    config,
    {
      action: 'deleteA1Row',
      a1SheetName: String(config?.a1SheetName || 'A1').trim(),
      targetMatch,
      ...(authToken ? { authToken } : {}),
    },
    'Xóa SKU Master A1 thất bại.',
  );
}

export function fetchOrderPackingModels(config) {
  // Luôn đọc danh bạ _Models ở DB chung (không gửi spreadsheetId/modelKey con)
  return getOrderPackingRequest({ ...config, spreadsheetId: '', modelKey: '' }, 'listModels');
}

export function inspectOrderPackingSpreadsheet(config, spreadsheetId) {
  return getOrderPackingRequest({ ...config, spreadsheetId: '', modelKey: '' }, 'inspectSpreadsheet', {
    spreadsheetId,
  });
}

export function upsertOrderPackingModel(config, payload, authToken = '') {
  return postOrderPackingRequest(
    { ...config, spreadsheetId: '', modelKey: '' },
    {
      action: 'upsertModel',
      ...payload,
      ...(authToken ? { authToken } : {}),
    },
    'Lưu Model thất bại.',
  );
}

export function setOrderPackingModelStatus(config, modelKey, status, authToken = '') {
  return postOrderPackingRequest(
    { ...config, spreadsheetId: '', modelKey: '' },
    {
      action: 'setModelStatus',
      modelKey,
      status,
      ...(authToken ? { authToken } : {}),
    },
    'Cập nhật trạng thái Model thất bại.',
  );
}
