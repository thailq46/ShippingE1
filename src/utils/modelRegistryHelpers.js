export const MODEL_COLOR_PRESETS = [
  '#6366f1', // Indigo
  '#0ea5e9', // Sky
  '#10b981', // Emerald
  '#f59e0b', // Amber
  '#ec4899', // Pink
  '#8b5cf6', // Violet
];

export const DEFAULT_LEGACY_MODEL = {
  modelKey: 'P26_CGY4',
  project: 'P26',
  modelName: 'CGY4',
  spreadsheetId: '',
  a1SheetName: 'A1',
  planSheetName: 'Plan ship',
  pkSheetName: 'Check sheet PK',
  status: 'active',
  color: '#6366f1',
  updatedAt: '',
  isLegacyDefault: true,
};

function cleanText(val) {
  return String(val ?? '')
    .replace(/[\u00A0\t\r\n]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

function isFormulaInjection(val) {
  return /^[=+\-@]/.test(String(val ?? '').trim());
}

/**
 * Tách Google Spreadsheet ID từ mọi dạng đường link hoặc chấp nhận trực tiếp ID hợp lệ.
 * VD: https://docs.google.com/spreadsheets/d/1AbC.../edit?gid=0#gid=0 -> "1AbC..."
 */
export function extractSpreadsheetId(input) {
  const raw = String(input ?? '').replace(/[\s\u00A0]+/g, '');
  if (!raw || isFormulaInjection(raw)) return '';

  // Link Google Sheets đầy đủ (/spreadsheets/d/<ID>...)
  const urlMatch = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{15,})/);
  if (urlMatch) return urlMatch[1];

  // Nếu người dùng dán trực tiếp Spreadsheet ID (chỉ chứa chữ, số, _, -, dài >= 20)
  if (/^[a-zA-Z0-9_-]{20,120}$/.test(raw) && !/^https?:/i.test(raw)) {
    return raw;
  }

  return '';
}

export function buildModelKey(project, modelName) {
  const normalize = (s) =>
    cleanText(s)
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[^A-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '');
  const p = normalize(project);
  const m = normalize(modelName);
  if (!p || !m) return '';
  return `${p}_${m}`;
}

export function normalizeModelRecord(raw) {
  const src = raw && typeof raw === 'object' ? raw : {};
  const project = cleanText(src.project).toUpperCase();
  const modelName = cleanText(src.modelName || src.model);
  const modelKey = cleanText(src.modelKey).toUpperCase() || buildModelKey(project, modelName);
  const spreadsheetId = extractSpreadsheetId(src.spreadsheetId || src.spreadsheetUrl);
  const color = /^#[0-9a-fA-F]{6}$/.test(String(src.color || '').trim())
    ? String(src.color).trim()
    : MODEL_COLOR_PRESETS[0];

  return {
    modelKey,
    project,
    modelName,
    spreadsheetId,
    a1SheetName: cleanText(src.a1SheetName) || 'A1',
    planSheetName: cleanText(src.planSheetName) || 'Plan ship',
    pkSheetName: cleanText(src.pkSheetName) || 'Check sheet PK',
    status: src.status === 'archived' ? 'archived' : 'active',
    color,
    updatedAt: String(src.updatedAt || '').trim(),
    isLegacyDefault: Boolean(src.isLegacyDefault),
  };
}

export function validateModelForm(
  rawForm,
  existingModels = [],
  { isEdit = false, originalKey = '' } = {},
) {
  const form = rawForm && typeof rawForm === 'object' ? rawForm : {};
  const errors = {};

  const project = cleanText(form.project).toUpperCase();
  const modelName = cleanText(form.modelName);
  const rawLink = cleanText(form.spreadsheetUrl ?? form.spreadsheetId);
  const spreadsheetId = extractSpreadsheetId(rawLink);
  const a1SheetName = cleanText(form.a1SheetName) || 'A1';
  const planSheetName = cleanText(form.planSheetName) || 'Plan ship';
  const pkSheetName = cleanText(form.pkSheetName) || 'Check sheet PK';
  const color = /^#[0-9a-fA-F]{6}$/.test(String(form.color || '').trim())
    ? String(form.color).trim()
    : MODEL_COLOR_PRESETS[0];

  if (!project) {
    errors.project = 'Vui lòng nhập tên dự án (VD: P26, P27).';
  } else if (isFormulaInjection(project) || project.length > 24) {
    errors.project = 'Tên dự án không hợp lệ (tối đa 24 ký tự).';
  }

  if (!modelName) {
    errors.modelName = 'Vui lòng nhập tên Model (VD: CGY4, 4CS4, PKK4).';
  } else if (isFormulaInjection(modelName) || modelName.length > 40) {
    errors.modelName = 'Tên Model không hợp lệ (tối đa 40 ký tự).';
  }

  if (!rawLink) {
    errors.spreadsheetUrl = 'Vui lòng dán đường link file Google Sheets.';
  } else if (!spreadsheetId) {
    errors.spreadsheetUrl =
      'Đường link Google Sheets chưa hợp lệ. Hãy copy nguyên link từ thanh địa chỉ (https://docs.google.com/spreadsheets/d/...).';
  }

  const checkSheetName = (name, key, label) => {
    if (!name || isFormulaInjection(name) || name.length > 100) {
      errors[key] = `Tên tab ${label} không hợp lệ.`;
    }
  };
  checkSheetName(a1SheetName, 'a1SheetName', 'Master A1');
  checkSheetName(planSheetName, 'planSheetName', 'Plan ship');
  checkSheetName(pkSheetName, 'pkSheetName', 'Check sheet PK');

  const modelKey = isEdit && originalKey
    ? cleanText(originalKey).toUpperCase()
    : buildModelKey(project, modelName);

  const list = Array.isArray(existingModels) ? existingModels : [];
  const origKeyNorm = cleanText(originalKey).toUpperCase();

  if (project && modelName && !errors.project && !errors.modelName) {
    const newKey = buildModelKey(project, modelName);
    const dupKey = list.find((m) => {
      const mk = cleanText(m.modelKey).toUpperCase();
      if (isEdit && mk === origKeyNorm) return false;
      return mk === newKey || buildModelKey(m.project, m.modelName) === newKey;
    });
    if (dupKey) {
      errors.modelName = `Model "${project} · ${modelName}" đã tồn tại.`;
    }
  }

  if (spreadsheetId && !errors.spreadsheetUrl) {
    const dupSheet = list.find((m) => {
      const mk = cleanText(m.modelKey).toUpperCase();
      if (isEdit && mk === origKeyNorm) return false;
      return m.spreadsheetId && m.spreadsheetId === spreadsheetId;
    });
    if (dupSheet) {
      errors.spreadsheetUrl = `File Google Sheets này đã được gắn cho "${dupSheet.project} · ${dupSheet.modelName}".`;
    }
  }

  return {
    ok: Object.keys(errors).length === 0,
    errors,
    value: {
      modelKey,
      project,
      modelName,
      spreadsheetId,
      a1SheetName,
      planSheetName,
      pkSheetName,
      color,
      status: form.status === 'archived' ? 'archived' : 'active',
    },
  };
}

export function groupModelsByProject(models = [], { includeArchived = false } = {}) {
  const safeList = Array.isArray(models) ? models : [];
  const filtered = includeArchived
    ? safeList
    : safeList.filter((m) => m.status !== 'archived');

  const byProject = {};
  const projects = [];
  for (const m of filtered) {
    const p = cleanText(m.project).toUpperCase() || 'OTHER';
    if (!byProject[p]) {
      byProject[p] = [];
      projects.push(p);
    }
    byProject[p].push(m);
  }
  return { projects, byProject, items: filtered };
}

export function formatModelBadgeLabel(model) {
  if (!model) return 'P26 · CGY4';
  const p = cleanText(model.project).toUpperCase();
  const m = cleanText(model.modelName);
  if (p && m) return `${p} · ${m}`;
  return m || p || 'CGY4';
}

export function sanitizeModelKeyForFile(model) {
  const key = buildModelKey(model?.project, model?.modelName);
  return key || 'ORDER_PACKING';
}
