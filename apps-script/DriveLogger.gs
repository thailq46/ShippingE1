/**
 * DeliveryHub — Centralized Google Drive Audit & Application Logger Middleware
 * ============================================================================
 * Chuẩn lưu trữ thực tế (Google Cloud Logging / Elastic / Datadog / Pino):
 * - Định dạng: .jsonl (JSON Lines / NDJSON — 1 dòng = 1 JSON object)
 * - Phân vùng: <LOG_FOLDER_ID>/Logs/YYYY-MM/deliveryhub-YYYY-MM-DD.jsonl
 * - Xoay file: tự tách .part2.jsonl, .part3.jsonl khi vượt 5 MB
 * - Múi giờ : Asia/Ho_Chi_Minh (UTC+7)
 * - Bảo mật : Tự động redact password, apiKey, token, secret, rawFileBase64
 * - An toàn : Non-blocking & Fail-safe (lỗi ghi log KHÔNG BAO GIỜ làm lỗi API)
 *
 * HƯỚNG DẪN DÙNG:
 * 1. Thêm file DriveLogger.gs này vào cùng project Apps Script với Code.gs (và OrderPacking.gs).
 * 2. (Tùy chọn) Vào Project Settings -> Script Properties:
 *    - LOG_FOLDER_ID      : ID thư mục gốc trên Drive (mặc định: thư mục ORDER PACKING của bạn).
 *    - LOG_RETENTION_DAYS : Số ngày giữ log (mặc định: 90).
 *    - LOG_LEVEL          : DEBUG | INFO | WARN | ERROR (mặc định: INFO).
 *    - LOG_ENABLED        : true | false (mặc định: true).
 * 3. Chạy thử hàm testDriveLogger() 1 lần để cấp quyền Google Drive và kiểm tra tạo file .jsonl.
 * 4. (Khuyên dùng) Vào Triggers -> Add Trigger -> cleanupOldLogFiles -> Time-driven -> Day timer.
 */

const DEFAULT_LOG_ROOT_FOLDER_ID = '16MPjw5LLU1gYIWtSkx2TrMmzG99bvyg7';
const DEFAULT_LOG_SUBFOLDER_NAME = 'Logs';
const DEFAULT_LOG_FILE_PREFIX = 'deliveryhub';
const DEFAULT_LOG_TIMEZONE_OFFSET_MIN = 420; // Asia/Ho_Chi_Minh (UTC+7)
const DEFAULT_MAX_LOG_FILE_BYTES = 5 * 1024 * 1024; // 5 MB / file
const DEFAULT_LOG_RETENTION_DAYS = 90;
const MAX_CLIENT_LOG_BATCH = 50;
const MAX_LOG_DEPTH = 5;
const MAX_LOG_STRING_LEN = 1200;

const LOG_LEVEL_PRIORITY = {
  DEBUG: 10,
  INFO: 20,
  WARN: 30,
  ERROR: 40,
};

const SENSITIVE_KEY_RE =
  /^(password|oldpassword|newpassword|passwordhash|password_hash|apikey|api_key|token|authtoken|auth_token|accesstoken|refreshtoken|jwt|jwtsecret|jwt_secret|authorization|cookie|secret|pin|settingspin|settings_pin|credential|credentials)$/i;

const ALWAYS_SKIP_AUDIT_ACTIONS = {
  ping: true,
  appendClientLogs: true,
};

const SKIP_AUDIT_ACTIONS = {
  ping: true,
  appendClientLogs: true,
  listModels: true,
  load: true,
  getColumnMapping: true,
  getAppConfig: true,
  inspectSpreadsheet: true,
};

function extractDriveFolderId_(rawValue) {
  const s = String(rawValue || '').trim();
  if (!s) return '';
  const urlMatch = /\/folders\/([a-zA-Z0-9_-]+)/.exec(s);
  if (urlMatch) return urlMatch[1];
  return s;
}

function getLogMimeType_() {
  try {
    if (typeof MimeType !== 'undefined' && MimeType.PLAIN_TEXT) {
      return MimeType.PLAIN_TEXT;
    }
  } catch (err) {
    // fallback below
  }
  return 'text/plain';
}

function detectDefaultFilePrefix_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const name = String(ss.getName() || '').toLowerCase();
      if (/order\s*packing|cgy4|4cs4|pkk4/.test(name)) return 'orderpacking';
      if (/shipping/.test(name)) return 'core';
    }
  } catch (err) {
    // ignore
  }
  return DEFAULT_LOG_FILE_PREFIX;
}

function getLoggerConfig() {
  let props = null;
  try {
    props = PropertiesService.getScriptProperties();
  } catch (err) {
    props = null;
  }
  const enabledRaw = props
    ? String(props.getProperty('LOG_ENABLED') || 'true').trim().toLowerCase()
    : 'true';
  const folderId = props
    ? String(props.getProperty('LOG_FOLDER_ID') || '').trim()
    : '';
  const prefixRaw = props
    ? String(props.getProperty('LOG_FILE_PREFIX') || '').trim()
    : '';
  const levelRaw = props
    ? String(props.getProperty('LOG_LEVEL') || 'INFO').trim().toUpperCase()
    : 'INFO';
  const retentionRaw = props
    ? parseInt(props.getProperty('LOG_RETENTION_DAYS') || '', 10)
    : NaN;
  const maxBytesRaw = props
    ? parseInt(props.getProperty('MAX_LOG_FILE_BYTES') || '', 10)
    : NaN;

  return {
    enabled: enabledRaw !== 'false' && enabledRaw !== '0',
    rootFolderId:
      extractDriveFolderId_(folderId) || DEFAULT_LOG_ROOT_FOLDER_ID,
    subfolderName: DEFAULT_LOG_SUBFOLDER_NAME,
    filePrefix: prefixRaw || detectDefaultFilePrefix_(),
    minLevel: LOG_LEVEL_PRIORITY[levelRaw] ? levelRaw : 'INFO',
    retentionDays:
      Number.isFinite(retentionRaw) && retentionRaw > 0
        ? retentionRaw
        : DEFAULT_LOG_RETENTION_DAYS,
    maxFileBytes:
      Number.isFinite(maxBytesRaw) && maxBytesRaw >= 1024
        ? maxBytesRaw
        : DEFAULT_MAX_LOG_FILE_BYTES,
  };
}

function pad2Log_(n) {
  return String(n).length < 2 ? '0' + n : String(n);
}

function formatLocalDateParts(dateInput, tzOffsetMinutes) {
  const dateObj = dateInput instanceof Date ? dateInput : new Date(dateInput);
  const safeDate = isNaN(dateObj.getTime()) ? new Date() : dateObj;
  const offsetMin = Number.isFinite(tzOffsetMinutes)
    ? tzOffsetMinutes
    : DEFAULT_LOG_TIMEZONE_OFFSET_MIN;
  const shifted = new Date(safeDate.getTime() + offsetMin * 60000);
  const yyyy = shifted.getUTCFullYear();
  const mm = pad2Log_(shifted.getUTCMonth() + 1);
  const dd = pad2Log_(shifted.getUTCDate());
  const hh = pad2Log_(shifted.getUTCHours());
  const mi = pad2Log_(shifted.getUTCMinutes());
  const ss = pad2Log_(shifted.getUTCSeconds());
  const sign = offsetMin >= 0 ? '+' : '-';
  const absOffset = Math.abs(offsetMin);
  const offH = pad2Log_(Math.floor(absOffset / 60));
  const offM = pad2Log_(absOffset % 60);
  return {
    iso: safeDate.toISOString(),
    monthKey: yyyy + '-' + mm,
    dateKey: yyyy + '-' + mm + '-' + dd,
    tsLocal:
      yyyy + '-' + mm + '-' + dd + ' ' + hh + ':' + mi + ':' + ss + ' ' + sign + offH + ':' + offM,
  };
}

function buildLogFileName(dateKey, partNumber, prefix) {
  const safePrefix = String(prefix || DEFAULT_LOG_FILE_PREFIX).replace(
    /[^a-zA-Z0-9_-]/g,
    '',
  );
  const safeDate = String(dateKey || '').replace(/[^0-9-]/g, '');
  const part = Math.max(1, parseInt(partNumber, 10) || 1);
  if (part === 1) return safePrefix + '-' + safeDate + '.jsonl';
  return safePrefix + '-' + safeDate + '.part' + part + '.jsonl';
}

function sanitizeForLog(value, depth, seen) {
  const curDepth = typeof depth === 'number' ? depth : 0;
  const visited = seen || [];

  if (value === null || value === undefined) return value;
  const t = typeof value;
  if (t === 'boolean' || t === 'number') {
    return Number.isFinite(value) || t === 'boolean' ? value : String(value);
  }
  if (t === 'string') {
    if (value.length > MAX_LOG_STRING_LEN) {
      return (
        value.slice(0, MAX_LOG_STRING_LEN) +
        '...[truncated:' +
        value.length +
        ']'
      );
    }
    return value;
  }
  if (t === 'function') return '[Function]';
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? '[InvalidDate]' : value.toISOString();
  }
  if (value instanceof Error || (t === 'object' && value.message && value.stack)) {
    return {
      name: String(value.name || 'Error'),
      message: sanitizeForLog(String(value.message || ''), curDepth + 1, visited),
      stack: value.stack
        ? sanitizeForLog(String(value.stack), curDepth + 1, visited)
        : undefined,
    };
  }
  if (curDepth >= MAX_LOG_DEPTH) return '[MaxDepth]';
  if (visited.indexOf(value) !== -1) return '[Circular]';

  visited.push(value);
  try {
    if (Array.isArray(value)) {
      const cap = Math.min(value.length, 50);
      const arr = [];
      for (let i = 0; i < cap; i++) {
        arr.push(sanitizeForLog(value[i], curDepth + 1, visited));
      }
      if (value.length > cap) {
        arr.push('[+' + (value.length - cap) + ' more items]');
      }
      return arr;
    }

    const out = {};
    const keys = Object.keys(value);
    const keyCap = Math.min(keys.length, 60);
    for (let i = 0; i < keyCap; i++) {
      const k = keys[i];
      if (SENSITIVE_KEY_RE.test(k)) {
        out[k] = '[REDACTED]';
      } else if (/base64/i.test(k) && typeof value[k] === 'string') {
        out[k] = '[BASE64_OMITTED:' + value[k].length + '_chars]';
      } else {
        out[k] = sanitizeForLog(value[k], curDepth + 1, visited);
      }
    }
    if (keys.length > keyCap) {
      out._omittedKeys = keys.length - keyCap;
    }
    return out;
  } finally {
    visited.pop();
  }
}

function generateTraceId() {
  try {
    return 'req_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  } catch (err) {
    return 'req_' + Math.random().toString(36).slice(2, 14);
  }
}

function extractActorHintFromToken(token) {
  try {
    const raw = String(token || '').trim();
    const parts = raw.split('.');
    if (parts.length !== 3) return null;
    let b64 = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    while (b64.length % 4 !== 0) b64 += '=';
    const jsonStr = Utilities.newBlob(
      Utilities.base64Decode(b64),
    ).getDataAsString('UTF-8');
    const payload = JSON.parse(jsonStr);
    if (!payload || !payload.username) return null;
    return {
      username: String(payload.username).slice(0, 64),
      role: String(payload.role || 'unknown').toLowerCase(),
    };
  } catch (err) {
    return null;
  }
}

function normalizeLogLevel(level) {
  const upper = String(level || 'INFO').trim().toUpperCase();
  return LOG_LEVEL_PRIORITY[upper] ? upper : 'INFO';
}

function shouldWriteLogLevel(level, minLevel) {
  const norm = normalizeLogLevel(level);
  const min = normalizeLogLevel(minLevel || 'INFO');
  return LOG_LEVEL_PRIORITY[norm] >= LOG_LEVEL_PRIORITY[min];
}

function normalizeLogEntry(rawEntry, defaults) {
  const src = rawEntry && typeof rawEntry === 'object' ? rawEntry : {};
  const def = defaults && typeof defaults === 'object' ? defaults : {};
  const parts = formatLocalDateParts(
    src.ts || def.ts || new Date(),
    DEFAULT_LOG_TIMEZONE_OFFSET_MIN,
  );
  const level = normalizeLogLevel(src.level || def.level || 'INFO');
  const entry = {
    ts: parts.iso,
    tsLocal: parts.tsLocal,
    level: level,
    source: String(src.source || def.source || 'backend').slice(0, 32),
    service: String(src.service || def.service || 'AppsScript').slice(0, 64),
    action: String(src.action || def.action || 'unknown').slice(0, 80),
    traceId: String(src.traceId || def.traceId || generateTraceId()).slice(0, 64),
    status: String(src.status || def.status || (level === 'ERROR' ? 'error' : 'ok')).slice(0, 32),
    durationMs:
      src.durationMs !== undefined && Number.isFinite(Number(src.durationMs))
        ? Math.max(0, Math.round(Number(src.durationMs)))
        : undefined,
    modelKey: src.modelKey ? String(src.modelKey).slice(0, 32) : undefined,
    actor: src.actor ? sanitizeForLog(src.actor) : undefined,
    route: src.route ? String(src.route).slice(0, 120) : undefined,
    message: sanitizeForLog(String(src.message || def.message || '')),
    error: src.error ? sanitizeForLog(src.error) : undefined,
    meta: src.meta ? sanitizeForLog(src.meta) : undefined,
  };
  // Strip undefined fields for compact JSONL lines
  const compact = {};
  Object.keys(entry).forEach(function (k) {
    if (entry[k] !== undefined) compact[k] = entry[k];
  });
  return {entry: compact, parts: parts};
}

function resolveLogRootFolder_(configuredId) {
  const id = extractDriveFolderId_(configuredId);
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (idErr) {
      Logger.log(
        'DriveLogger: getFolderById("' +
          id +
          '") failed (' +
          (idErr && idErr.message ? idErr.message : idErr) +
          '), trying auto-discover...',
      );
    }
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const ssFile = DriveApp.getFileById(ss.getId());
      const parents = ssFile.getParents();
      if (parents.hasNext()) {
        const parent = parents.next();
        try {
          PropertiesService.getScriptProperties().setProperty(
            'LOG_FOLDER_ID',
            parent.getId(),
          );
        } catch (propErr) {
          // ignore
        }
        return parent;
      }
    }
  } catch (parentErr) {
    // try name search next
  }

  const byName = DriveApp.getFoldersByName('ORDER PACKING');
  if (byName.hasNext()) {
    const found = byName.next();
    try {
      PropertiesService.getScriptProperties().setProperty(
        'LOG_FOLDER_ID',
        found.getId(),
      );
    } catch (propErr) {
      // ignore
    }
    return found;
  }

  throw new Error(
    'Không tìm thấy thư mục log trên Drive (LOG_FOLDER_ID="' +
      id +
      '"). Hãy đặt đúng ID thư mục vào Script Properties → LOG_FOLDER_ID.',
  );
}

function getOrCreateSubfolder_(parentFolder, name) {
  const iter = parentFolder.getFoldersByName(name);
  if (iter.hasNext()) return iter.next();
  return parentFolder.createFolder(name);
}

function selectWritableLogFile(monthFolder, dateKey, maxBytes, prefix) {
  const limit = Number.isFinite(maxBytes) && maxBytes >= 1024
    ? maxBytes
    : DEFAULT_MAX_LOG_FILE_BYTES;
  let part = 1;
  while (part <= 999) {
    const fileName = buildLogFileName(dateKey, part, prefix);
    const iter = monthFolder.getFilesByName(fileName);
    if (!iter.hasNext()) {
      return {file: null, fileName: fileName, part: part};
    }
    const existing = iter.next();
    if (existing.getSize() < limit) {
      return {file: existing, fileName: fileName, part: part};
    }
    part += 1;
  }
  const fallbackName = buildLogFileName(dateKey, 999, prefix);
  return {file: null, fileName: fallbackName, part: 999};
}

function utf8ByteLength_(str) {
  try {
    return Utilities.newBlob(String(str || ''), 'text/plain').getBytes().length;
  } catch (err) {
    return String(str || '').length;
  }
}

function appendJsonlEntries(rawEntries, opts) {
  const cfg = Object.assign({}, getLoggerConfig(), opts || {});
  if (!cfg.enabled) return {ok: true, written: 0, skipped: 'DISABLED'};
  const list = Array.isArray(rawEntries) ? rawEntries : [rawEntries];
  if (list.length === 0) return {ok: true, written: 0};

  // Group normalized lines by monthKey + dateKey
  const buckets = {};
  let accepted = 0;
  for (let i = 0; i < list.length; i++) {
    const normalized = normalizeLogEntry(list[i], opts);
    if (!shouldWriteLogLevel(normalized.entry.level, cfg.minLevel)) continue;
    const key = normalized.parts.monthKey + '|' + normalized.parts.dateKey;
    if (!buckets[key]) {
      buckets[key] = {
        monthKey: normalized.parts.monthKey,
        dateKey: normalized.parts.dateKey,
        lines: [],
      };
    }
    buckets[key].lines.push(JSON.stringify(normalized.entry));
    accepted += 1;
  }
  if (accepted === 0) return {ok: true, written: 0, skipped: 'FILTERED_BY_LEVEL'};

  let lock = null;
  let lockAcquired = false;
  let lastStep = 'tryLock';
  try {
    lock = LockService.getScriptLock();
    lockAcquired = lock.tryLock(3000);
    if (!lockAcquired) {
      Logger.log('DriveLogger skipped: lock busy');
      return {ok: false, written: 0, step: lastStep, error: 'LOCK_BUSY'};
    }

    lastStep = 'resolveRootFolder';
    const rootFolder = resolveLogRootFolder_(cfg.rootFolderId);
    lastStep = 'getOrCreateLogsFolder';
    const logsFolder = getOrCreateSubfolder_(rootFolder, cfg.subfolderName);
    const mimeType = getLogMimeType_();
    const writtenFiles = [];
    const fileStats = {};

    Object.keys(buckets).forEach(function (bucketKey) {
      const bucket = buckets[bucketKey];
      lastStep = 'getOrCreateMonthFolder';
      const monthFolder = getOrCreateSubfolder_(logsFolder, bucket.monthKey);
      const chunk = bucket.lines.join('\n') + '\n';
      const chunkBytes = utf8ByteLength_(chunk);

      lastStep = 'selectWritableLogFile';
      const target = selectWritableLogFile(
        monthFolder,
        bucket.dateKey,
        cfg.maxFileBytes,
        cfg.filePrefix,
      );

      if (!target.file) {
        lastStep = 'createFile';
        const created = monthFolder.createFile(
          target.fileName,
          chunk,
          mimeType,
        );
        writtenFiles.push(created.getName());
        fileStats[created.getName()] = {
          mode: 'created',
          totalLines: bucket.lines.length,
        };
      } else {
        const existingSize = target.file.getSize();
        if (existingSize > 0 && existingSize + chunkBytes > cfg.maxFileBytes) {
          lastStep = 'rotateCreateFile';
          const nextName = buildLogFileName(
            bucket.dateKey,
            target.part + 1,
            cfg.filePrefix,
          );
          const rolled = monthFolder.createFile(nextName, chunk, mimeType);
          writtenFiles.push(rolled.getName());
          fileStats[rolled.getName()] = {
            mode: 'rotated',
            totalLines: bucket.lines.length,
          };
        } else {
          lastStep = 'appendSetContent';
          const prev = target.file.getBlob().getDataAsString('UTF-8');
          const sep = prev && !prev.endsWith('\n') ? '\n' : '';
          const merged = prev + sep + chunk;
          target.file.setContent(merged);
          writtenFiles.push(target.file.getName());
          fileStats[target.file.getName()] = {
            mode: 'appended',
            totalLines: merged.trim() ? merged.trim().split('\n').length : 0,
          };
        }
      }
    });

    return {
      ok: true,
      written: accepted,
      rootFolderName: rootFolder.getName(),
      rootFolderId: rootFolder.getId(),
      files: writtenFiles,
      stats: fileStats,
    };
  } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    Logger.log(
      'DriveLogger error (non-blocking) at [' +
        lastStep +
        '] folderId=' +
        cfg.rootFolderId +
        ': ' +
        msg,
    );
    return {
      ok: false,
      written: 0,
      step: lastStep,
      rootFolderId: cfg.rootFolderId,
      error: msg,
    };
  } finally {
    if (lockAcquired && lock) {
      try {
        lock.releaseLock();
      } catch (relErr) {
        // ignore
      }
    }
  }
}

function recordAuditLog(entry) {
  return appendJsonlEntries([entry]);
}

function recordClientLogBatch(rawLogs, context) {
  if (!Array.isArray(rawLogs) || rawLogs.length === 0) {
    return {ok: true, written: 0, dropped: 0};
  }
  const capped = rawLogs.slice(0, MAX_CLIENT_LOG_BATCH);
  const dropped = Math.max(0, rawLogs.length - capped.length);
  const entries = capped.map(function (item) {
    const obj = item && typeof item === 'object' ? item : {message: String(item)};
    return Object.assign({}, obj, {
      source: 'frontend',
      service: obj.service || 'DeliveryHub-Web',
      actor: obj.actor || (context && context.actor) || undefined,
    });
  });
  const res = appendJsonlEntries(entries);
  res.dropped = dropped;
  return res;
}

function parseJsonResponseSafe_(responseObj) {
  try {
    if (!responseObj || typeof responseObj.getContent !== 'function') return null;
    const text = responseObj.getContent();
    if (!text) return null;
    return JSON.parse(text);
  } catch (err) {
    return null;
  }
}

function parseRequestMeta_(method, e) {
  const meta = {method: method, action: 'unknown', params: {}, actor: null, modelKey: ''};
  try {
    if (method === 'GET') {
      const p = (e && e.parameter) || {};
      meta.action = String(p.action || 'ping');
      meta.modelKey = String(p.modelKey || '');
      meta.actor = extractActorHintFromToken(p.token || p.authToken);
      meta.params = sanitizeForLog(p);
    } else {
      const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
      const body = JSON.parse(raw);
      meta.action = String(body.action || 'unknown');
      meta.modelKey = String(body.modelKey || '');
      meta.actor = extractActorHintFromToken(body.token || body.authToken);
      meta.params = sanitizeForLog(body);
    }
  } catch (err) {
    meta.params = {parseError: String(err && err.message ? err.message : err)};
  }
  return meta;
}

function withAuditLogMiddleware(serviceName, method, e, handlerFn) {
  const startMs = Date.now();
  const traceId = generateTraceId();
  const reqMeta = parseRequestMeta_(method, e);
  const alwaysSkip = Boolean(ALWAYS_SKIP_AUDIT_ACTIONS[reqMeta.action]);
  const skipOnSuccess = Boolean(SKIP_AUDIT_ACTIONS[reqMeta.action]);

  try {
    const response = handlerFn();
    if (!alwaysSkip) {
      const parsed = parseJsonResponseSafe_(response);
      const isOk = parsed ? parsed.ok !== false : true;
      // Bỏ qua ghi Drive khi các action đọc (load/listModels/...) thành công để giảm 2-4s latency & tránh tranh chấp lock;
      // vẫn ghi lại ngay lập tức nếu request đọc bị lỗi/rejected hoặc bất kỳ action ghi nào!
      if (!(skipOnSuccess && isOk)) {
        recordAuditLog({
          level: isOk ? 'INFO' : 'WARN',
          source: 'backend',
          service: serviceName,
          action: method + ':' + reqMeta.action,
          traceId: traceId,
          actor: reqMeta.actor,
          modelKey: reqMeta.modelKey,
          status: isOk ? 'ok' : 'rejected',
          durationMs: Date.now() - startMs,
          message: isOk
            ? method + ' ' + reqMeta.action + ' succeeded'
            : method + ' ' + reqMeta.action + ' rejected: ' + String(parsed.error || ''),
          error: isOk ? undefined : String(parsed.error || 'UNKNOWN_ERROR'),
          meta: reqMeta.params,
        });
      }
    }
    return response;
  } catch (err) {
    if (!alwaysSkip) {
      recordAuditLog({
        level: 'ERROR',
        source: 'backend',
        service: serviceName,
        action: method + ':' + reqMeta.action,
        traceId: traceId,
        actor: reqMeta.actor,
        modelKey: reqMeta.modelKey,
        status: 'exception',
        durationMs: Date.now() - startMs,
        message: method + ' ' + reqMeta.action + ' threw exception',
        error: err,
        meta: reqMeta.params,
      });
    }
    throw err;
  }
}

function cleanupOldLogFiles(retentionDaysOverride) {
  const cfg = getLoggerConfig();
  const keepDays =
    Number.isFinite(Number(retentionDaysOverride)) &&
    Number(retentionDaysOverride) > 0
      ? Number(retentionDaysOverride)
      : cfg.retentionDays;
  const cutoffMs = Date.now() - keepDays * 86400000;
  let deletedCount = 0;

  try {
    const rootFolder = DriveApp.getFolderById(cfg.rootFolderId);
    const logsIter = rootFolder.getFoldersByName(cfg.subfolderName);
    if (!logsIter.hasNext()) return {ok: true, deleted: 0};
    const logsFolder = logsIter.next();

    const monthIter = logsFolder.getFolders();
    while (monthIter.hasNext()) {
      const monthFolder = monthIter.next();
      const filesIter = monthFolder.getFiles();
      while (filesIter.hasNext()) {
        const file = filesIter.next();
        const name = file.getName();
        const m = /(\d{4})-(\d{2})-(\d{2})/.exec(name);
        if (!m || !/\.jsonl$/i.test(name)) continue;
        const fileDateMs = Date.UTC(
          parseInt(m[1], 10),
          parseInt(m[2], 10) - 1,
          parseInt(m[3], 10),
        );
        if (fileDateMs < cutoffMs) {
          file.setTrashed(true);
          deletedCount += 1;
        }
      }
      // Clean up empty month folders
      if (!monthFolder.getFiles().hasNext() && !monthFolder.getFolders().hasNext()) {
        monthFolder.setTrashed(true);
      }
    }
    return {ok: true, deleted: deletedCount, retentionDays: keepDays};
  } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    Logger.log('cleanupOldLogFiles error: ' + msg);
    return {ok: false, deleted: deletedCount, error: msg};
  }
}

/**
 * Chạy trực tiếp 1 lần trong trình soạn thảo Apps Script để cấp quyền Drive
 * và kiểm tra tạo thư mục Logs/YYYY-MM/deliveryhub-YYYY-MM-DD.jsonl.
 */
function testDriveLogger() {
  const res = recordAuditLog({
    level: 'INFO',
    source: 'backend',
    service: 'DriveLogger.gs',
    action: 'TEST:healthcheck',
    status: 'ok',
    durationMs: 1,
    message: 'Kiểm tra ghi log JSONL vào Google Drive thành công!',
    meta: {samplePassword: 'hidden', apiKey: 'must-be-redacted', ok: true},
  });
  Logger.log('testDriveLogger result: ' + JSON.stringify(res));
  return res;
}
