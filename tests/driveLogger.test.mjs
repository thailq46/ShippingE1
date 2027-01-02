import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {createLogger, sanitizeLogData} from '../src/utils/logger.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

// ==================== MOCK GOOGLE DRIVE ====================

function createMockDrive() {
  const foldersById = new Map();
  let idSeq = 0;

  function makeFile(name, initialContent = '') {
    let content = String(initialContent);
    let trashed = false;
    return {
      getName: () => name,
      getSize: () => Buffer.byteLength(content, 'utf8'),
      getBlob: () => ({getDataAsString: () => content}),
      setContent: (next) => {
        content = String(next);
      },
      setTrashed: (v) => {
        trashed = Boolean(v);
      },
      isTrashed: () => trashed,
      _read: () => content,
    };
  }

  function makeIter(items) {
    let idx = 0;
    return {
      hasNext: () => idx < items.length,
      next: () => items[idx++],
    };
  }

  function makeFolder(name, id = null) {
    const folderId = id || `fld_${++idSeq}`;
    const subfolders = [];
    const files = [];
    const folder = {
      getId: () => folderId,
      getName: () => name,
      _trashed: false,
      _subfolders: subfolders,
      _files: files,
      setTrashed: (v) => {
        folder._trashed = Boolean(v);
      },
      getFoldersByName: (n) =>
        makeIter(subfolders.filter((f) => !f._trashed && f.getName() === n)),
      getFolders: () => makeIter(subfolders.filter((f) => !f._trashed)),
      createFolder: (n) => {
        const sub = makeFolder(n);
        subfolders.push(sub);
        return sub;
      },
      getFilesByName: (n) =>
        makeIter(files.filter((f) => !f.isTrashed() && f.getName() === n)),
      getFiles: () => makeIter(files.filter((f) => !f.isTrashed())),
      createFile: (n, content = '') => {
        const file = makeFile(n, content);
        files.push(file);
        return file;
      },
    };
    foldersById.set(folderId, folder);
    return folder;
  }

  const rootFolder = makeFolder(
    'ORDER PACKING',
    '16MPjw5LLU1gYIWtSkx2TrMmzG99bvyg7',
  );

  return {
    rootFolder,
    foldersById,
    DriveApp: {
      getFolderById: (id) => {
        const f = foldersById.get(id);
        if (!f) throw new Error(`Folder not found: ${id}`);
        return f;
      },
    },
    readAllJsonlFiles: () => {
      const out = {};
      const walk = (fld, prefix = '') => {
        for (const f of fld._files) {
          if (!f.isTrashed()) {
            out[`${prefix}${f.getName()}`] = f._read();
          }
        }
        for (const sub of fld._subfolders) {
          if (!sub._trashed) walk(sub, `${prefix}${sub.getName()}/`);
        }
      };
      walk(rootFolder);
      return out;
    },
  };
}

function makeMockSheet(name, initialRows = []) {
  const data = initialRows.map((r) => [...r]);
  const ensureSize = (r, c) => {
    while (data.length < r) data.push([]);
    while (data[r - 1].length < c) data[r - 1].push('');
  };
  return {
    name,
    _data: data,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    setFrozenRows: () => {},
    appendRow: (row) => data.push([...row]),
    deleteRow: (rowNum) => data.splice(rowNum - 1, 1),
    getRange: (r, c, nr = 1, nc = 1) => ({
      getValues: () => {
        const out = [];
        for (let i = 0; i < nr; i += 1) {
          const row = [];
          const src = data[r - 1 + i] || [];
          for (let j = 0; j < nc; j += 1) row.push(src[c - 1 + j] ?? '');
          out.push(row);
        }
        return out;
      },
      setValues: (vals) => {
        for (let i = 0; i < vals.length; i += 1) {
          ensureSize(r + i, c + vals[i].length - 1);
          for (let j = 0; j < vals[i].length; j += 1) {
            data[r - 1 + i][c - 1 + j] = vals[i][j];
          }
        }
      },
      setValue: (val) => {
        ensureSize(r, c);
        data[r - 1][c - 1] = val;
      },
    }),
  };
}

function createGasEnv({
  withCodeGs = false,
  propsInit = {},
  tryLockResult = true,
  driveOverride = null,
} = {}) {
  const drive = createMockDrive();
  const props = new Map(Object.entries(propsInit));
  const loggedLines = [];
  const sheetMap = new Map();

  const ss = {
    getName: () => 'SHIPPING[G]',
    getSheetByName: (n) => sheetMap.get(n) || null,
    insertSheet: (n) => {
      const s = makeMockSheet(n, []);
      sheetMap.set(n, s);
      return s;
    },
  };

  const toSigned = (buf) => Array.from(buf, (b) => (b > 127 ? b - 256 : b));
  const fromSigned = (arr) =>
    Buffer.from(arr.map((b) => (b < 0 ? b + 256 : b)));

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    Buffer,
    Logger: {log: (msg) => loggedLines.push(String(msg))},
    DriveApp: driveOverride || drive.DriveApp,
    SpreadsheetApp: {getActiveSpreadsheet: () => ss, flush: () => {}},
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => props.get(k) || '',
        setProperty: (k, v) => props.set(k, String(v)),
      }),
    },
    LockService: {
      getScriptLock: () => ({
        waitLock: () => {},
        tryLock: () => tryLockResult,
        releaseLock: () => {},
      }),
    },
    Session: {getActiveUser: () => ({getEmail: () => ''})},
    Utilities: {
      Charset: {UTF_8: 'utf8'},
      DigestAlgorithm: {SHA_256: 'sha256'},
      getUuid: () => crypto.randomUUID(),
      newBlob: (input) => {
        const buf = Array.isArray(input)
          ? fromSigned(input)
          : Buffer.from(String(input), 'utf8');
        return {
          getBytes: () => toSigned(buf),
          getDataAsString: () => buf.toString('utf8'),
        };
      },
      base64EncodeWebSafe: (bytes) =>
        fromSigned(bytes)
          .toString('base64')
          .replace(/\+/g, '-')
          .replace(/\//g, '_'),
      base64Decode: (b64) => toSigned(Buffer.from(String(b64), 'base64')),
      computeDigest: (_alg, text) =>
        toSigned(
          crypto.createHash('sha256').update(String(text), 'utf8').digest(),
        ),
      computeHmacSha256Signature: (data, secret) =>
        toSigned(
          crypto
            .createHmac('sha256', String(secret))
            .update(String(data), 'utf8')
            .digest(),
        ),
    },
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: (text) => ({
        text,
        setMimeType() {
          return {getContent: () => text};
        },
      }),
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(readText('apps-script/DriveLogger.gs'), sandbox, {
    filename: 'DriveLogger.gs',
  });
  if (withCodeGs) {
    vm.runInContext(readText('apps-script/Code.gs'), sandbox, {
      filename: 'Code.gs',
    });
  }
  return {sandbox, drive, props, loggedLines};
}

function makeFakeJwt(payload) {
  const enc = (o) =>
    Buffer.from(JSON.stringify(o), 'utf8')
      .toString('base64')
      .replace(/\+/g, '-')
      .replace(/\//g, '_')
      .replace(/=+$/g, '');
  return `${enc({alg: 'HS256', typ: 'JWT'})}.${enc(payload)}.fakesig`;
}

// ==================== BACKEND DriveLogger.gs TESTS ====================

test('DriveLogger formatLocalDateParts handles UTC+7 day rollover & invalid dates', () => {
  const {sandbox} = createGasEnv();

  // 17:05 UTC on Jan 1 = 00:05 UTC+7 on Jan 2!
  const vnMidnight = sandbox.formatLocalDateParts(
    '2027-01-01T17:05:09.000Z',
    420,
  );
  assert.equal(vnMidnight.monthKey, '2027-01');
  assert.equal(vnMidnight.dateKey, '2027-01-02');
  assert.equal(vnMidnight.tsLocal, '2027-01-02 00:05:09 +07:00');

  // Negative timezone offset
  const ny = sandbox.formatLocalDateParts('2027-01-01T02:00:00.000Z', -300);
  assert.equal(ny.dateKey, '2026-12-31');
  assert.equal(ny.tsLocal, '2026-12-31 21:00:00 -05:00');

  // Invalid date safely falls back to current date
  const fallback = sandbox.formatLocalDateParts('not-a-date', 420);
  assert.match(fallback.dateKey, /^\d{4}-\d{2}-\d{2}$/);
});

test('DriveLogger buildLogFileName formats part numbers and strips unsafe chars', () => {
  const {sandbox} = createGasEnv();
  assert.equal(
    sandbox.buildLogFileName('2027-01-02', 1),
    'deliveryhub-2027-01-02.jsonl',
  );
  assert.equal(
    sandbox.buildLogFileName('2027-01-02', 2),
    'deliveryhub-2027-01-02.part2.jsonl',
  );
  assert.equal(
    sandbox.buildLogFileName('../2027-01-02', 3, 'app/log!'),
    'applog-2027-01-02.part3.jsonl',
  );
});

test('DriveLogger sanitizeForLog redacts secrets deeply, summarizes base64, handles circular/depth/truncation', () => {
  const {sandbox} = createGasEnv();
  const circ = {name: 'root'};
  circ.self = circ;

  const deep = {a: {b: {c: {d: {e: {f: 'too-deep'}}}}}};
  const bigStr = 'x'.repeat(2000);
  const bigArr = Array.from({length: 60}, (_, i) => i);

  const sanitized = sandbox.sanitizeForLog({
    password: 'secret',
    oldPassword: 'old',
    newPassword: 'new',
    apiKey: 'key123',
    token: 'jwt.tok.en',
    authToken: 'auth.tok',
    jwtSecret: 'shhh',
    authorization: 'Bearer abc',
    rawFileBase64: 'UEsDBBQAAAAIA...',
    nested: {pin: '9999', safe: 'ok'},
    circ,
    deep,
    bigStr,
    bigArr,
    err: new Error('Boom'),
    fn: () => {},
    badNum: NaN,
  });

  for (const k of [
    'password',
    'oldPassword',
    'newPassword',
    'apiKey',
    'token',
    'authToken',
    'jwtSecret',
    'authorization',
  ]) {
    assert.equal(sanitized[k], '[REDACTED]');
  }
  assert.equal(sanitized.nested.pin, '[REDACTED]');
  assert.equal(sanitized.nested.safe, 'ok');
  assert.match(sanitized.rawFileBase64, /^\[BASE64_OMITTED:\d+_chars\]$/);
  assert.equal(sanitized.circ.self, '[Circular]');
  assert.equal(sanitized.deep.a.b.c.d, '[MaxDepth]');
  assert.match(sanitized.bigStr, /\.\.\.\[truncated:2000\]$/);
  assert.equal(sanitized.bigArr.length, 51);
  assert.equal(sanitized.bigArr[50], '[+10 more items]');
  assert.equal(sanitized.err.name, 'Error');
  assert.equal(sanitized.err.message, 'Boom');
  assert.equal(sanitized.fn, '[Function]');
  assert.equal(sanitized.badNum, 'NaN');
});

test('DriveLogger appendJsonlEntries writes daily JSONL under Logs/YYYY-MM/, splits dates & rotates by size', () => {
  const {sandbox, drive} = createGasEnv({
    propsInit: {MAX_LOG_FILE_BYTES: '1024'},
  });

  // Two entries on 2027-01-02 and one on 2027-01-03
  const r1 = sandbox.appendJsonlEntries([
    {
      ts: '2027-01-02T03:00:00.000Z',
      level: 'INFO',
      action: 'a1',
      message: 'msg1',
    },
    {
      ts: '2027-01-02T04:00:00.000Z',
      level: 'WARN',
      action: 'a2',
      message: 'msg2',
    },
    {
      ts: '2027-01-03T04:00:00.000Z',
      level: 'ERROR',
      action: 'a3',
      message: 'msg3',
    },
  ]);
  assert.equal(r1.ok, true);
  assert.equal(r1.written, 3);

  // Trigger size rotation (> 1024 bytes) on 2027-01-02
  const bigMsg = 'M'.repeat(900);
  const r2 = sandbox.appendJsonlEntries({
    ts: '2027-01-02T05:00:00.000Z',
    level: 'INFO',
    action: 'big1',
    message: bigMsg,
  });
  const r3 = sandbox.appendJsonlEntries({
    ts: '2027-01-02T06:00:00.000Z',
    level: 'INFO',
    action: 'big2',
    message: bigMsg,
  });
  assert.equal(r2.ok, true);
  assert.equal(r3.ok, true);

  const files = drive.readAllJsonlFiles();
  assert.ok(files['Logs/2027-01/core-2027-01-02.jsonl']);
  assert.ok(files['Logs/2027-01/core-2027-01-02.part2.jsonl']);
  assert.ok(files['Logs/2027-01/core-2027-01-03.jsonl']);

  // Second write to same file must append (never overwrite!) and report totalLines
  const singleEnv = createGasEnv({propsInit: {LOG_FILE_PREFIX: 'orderpacking'}});
  const w1 = singleEnv.sandbox.recordAuditLog({
    ts: '2027-01-02T10:00:00.000Z',
    level: 'INFO',
    action: 'first',
    message: 'line 1',
  });
  const w2 = singleEnv.sandbox.recordAuditLog({
    ts: '2027-01-02T10:01:00.000Z',
    level: 'INFO',
    action: 'second',
    message: 'line 2',
  });
  assert.equal(w1.stats['orderpacking-2027-01-02.jsonl'].mode, 'created');
  assert.equal(w1.stats['orderpacking-2027-01-02.jsonl'].totalLines, 1);
  assert.equal(w2.stats['orderpacking-2027-01-02.jsonl'].mode, 'appended');
  assert.equal(w2.stats['orderpacking-2027-01-02.jsonl'].totalLines, 2);
  const opLines = singleEnv.drive
    .readAllJsonlFiles()['Logs/2027-01/orderpacking-2027-01-02.jsonl']
    .trim()
    .split('\n');
  assert.equal(opLines.length, 2);
  assert.equal(JSON.parse(opLines[0]).action, 'first');
  assert.equal(JSON.parse(opLines[1]).action, 'second');

  // Every single line across all JSONL files must be valid JSON
  for (const [fname, content] of Object.entries(files)) {
    const lines = content.trim().split('\n');
    for (const line of lines) {
      const parsed = JSON.parse(line);
      assert.ok(
        parsed.ts && parsed.tsLocal && parsed.level,
        `Invalid JSONL line in ${fname}`,
      );
    }
  }
});

test('DriveLogger respects LOG_ENABLED, LOG_LEVEL, lock contention & Drive exceptions without throwing', () => {
  const disabled = createGasEnv({propsInit: {LOG_ENABLED: 'false'}});
  const resDis = disabled.sandbox.recordAuditLog({
    level: 'ERROR',
    message: 'nope',
  });
  assert.equal(resDis.written, 0);
  assert.equal(resDis.skipped, 'DISABLED');

  const warnOnly = createGasEnv({propsInit: {LOG_LEVEL: 'WARN'}});
  const resInfo = warnOnly.sandbox.recordAuditLog({
    level: 'INFO',
    message: 'skip me',
  });
  assert.equal(resInfo.written, 0);
  assert.equal(resInfo.skipped, 'FILTERED_BY_LEVEL');
  const resWarn = warnOnly.sandbox.recordAuditLog({
    level: 'WARN',
    message: 'keep me',
  });
  assert.equal(resWarn.written, 1);

  const busy = createGasEnv({tryLockResult: false});
  const resBusy = busy.sandbox.recordAuditLog({level: 'INFO', message: 'busy'});
  assert.equal(resBusy.ok, false);
  assert.equal(resBusy.error, 'LOCK_BUSY');

  const broken = createGasEnv({
    driveOverride: {
      getFolderById: () => {
        throw new Error('Drive quota exceeded');
      },
      getFoldersByName: () => ({hasNext: () => false}),
    },
  });
  const resErr = broken.sandbox.recordAuditLog({
    level: 'INFO',
    message: 'boom',
  });
  assert.equal(resErr.ok, false);
  assert.equal(resErr.step, 'resolveRootFolder');
  assert.match(resErr.error, /Không tìm thấy thư mục log/);

  // Ensures DriveLogger uses MimeType.PLAIN_TEXT / text/plain (never unsupported application/x-ndjson)
  // and extracts folder ID when user pastes a full Drive URL into LOG_FOLDER_ID.
  const dlSrc = readText('apps-script/DriveLogger.gs');
  assert.doesNotMatch(dlSrc, /application\/x-ndjson/);
  assert.match(dlSrc, /MimeType\.PLAIN_TEXT/);
  assert.equal(
    broken.sandbox.extractDriveFolderId_(
      'https://drive.google.com/drive/u/0/folders/16MPjw5LLU1gYIWtSkx2TrMmzG99bvyg7',
    ),
    '16MPjw5LLU1gYIWtSkx2TrMmzG99bvyg7',
  );
});

test('DriveLogger recordClientLogBatch caps batch at 50 and forces source=frontend', () => {
  const {sandbox, drive} = createGasEnv();
  const many = Array.from({length: 65}, (_, i) => ({
    ts: '2027-01-02T09:00:00.000Z',
    level: 'INFO',
    source: 'spoofed-backend',
    action: `ev_${i}`,
    meta: {password: `p_${i}`},
  }));
  const res = sandbox.recordClientLogBatch(many, {
    actor: {username: 'u1', role: 'user'},
  });
  assert.equal(res.ok, true);
  assert.equal(res.written, 50);
  assert.equal(res.dropped, 15);

  const files = drive.readAllJsonlFiles();
  const lines = files['Logs/2027-01/core-2027-01-02.jsonl']
    .trim()
    .split('\n');
  assert.equal(lines.length, 50);
  const first = JSON.parse(lines[0]);
  assert.equal(first.source, 'frontend');
  assert.equal(first.meta.password, '[REDACTED]');
  assert.equal(first.actor.username, 'u1');
});

test('DriveLogger withAuditLogMiddleware logs INFO/WARN/ERROR, extracts JWT actor, skips ping & rethrows errors', () => {
  const {sandbox, drive} = createGasEnv();
  const fakeTok = makeFakeJwt({username: 'v1584553_sp', role: 'super_admin'});

  // Success POST
  sandbox.withAuditLogMiddleware(
    'Code.gs',
    'POST',
    {
      postData: {
        contents: JSON.stringify({
          action: 'deleteVersion',
          token: fakeTok,
          apiKey: 'k',
        }),
      },
    },
    () =>
      sandbox.ContentService.createTextOutput(
        JSON.stringify({ok: true}),
      ).setMimeType('application/json'),
  );

  // Rejected POST -> WARN
  sandbox.withAuditLogMiddleware(
    'Code.gs',
    'POST',
    {postData: {contents: JSON.stringify({action: 'saveAppConfig'})}},
    () =>
      sandbox.ContentService.createTextOutput(
        JSON.stringify({ok: false, error: 'FORBIDDEN_SUPER_ADMIN_ONLY'}),
      ).setMimeType('application/json'),
  );

  // Noisy ping -> skipped
  sandbox.withAuditLogMiddleware(
    'Code.gs',
    'GET',
    {parameter: {action: 'ping'}},
    () =>
      sandbox.ContentService.createTextOutput(
        JSON.stringify({ok: true}),
      ).setMimeType('application/json'),
  );

  // Thrown exception -> logged as ERROR & rethrown
  assert.throws(() => {
    sandbox.withAuditLogMiddleware(
      'OrderPacking.gs',
      'POST',
      {postData: {contents: JSON.stringify({action: 'crashTest'})}},
      () => {
        throw new Error('Unexpected boom');
      },
    );
  }, /Unexpected boom/);

  const files = drive.readAllJsonlFiles();
  const allText = Object.values(files).join('\n');
  const entries = allText
    .trim()
    .split('\n')
    .map((l) => JSON.parse(l));
  assert.equal(entries.length, 3); // ping skipped
  assert.equal(entries[0].level, 'INFO');
  assert.equal(entries[0].actor.username, 'v1584553_sp');
  assert.equal(entries[0].meta.token, '[REDACTED]');
  assert.equal(entries[0].meta.apiKey, '[REDACTED]');
  assert.equal(entries[1].level, 'WARN');
  assert.equal(entries[1].error, 'FORBIDDEN_SUPER_ADMIN_ONLY');
  assert.equal(entries[2].level, 'ERROR');
  assert.equal(entries[2].error.message, 'Unexpected boom');
});

test('DriveLogger cleanupOldLogFiles removes expired JSONL files and empty month folders while keeping recent logs', () => {
  const {sandbox, drive} = createGasEnv();
  const logsFld = drive.rootFolder.createFolder('Logs');
  const oldMonth = logsFld.createFolder('2025-01');
  const oldFile = oldMonth.createFile('deliveryhub-2025-01-01.jsonl', '{}\n');
  const curMonth = logsFld.createFolder('2027-01');
  const curFile = curMonth.createFile('deliveryhub-2027-01-02.jsonl', '{}\n');
  const nonLogFile = curMonth.createFile('notes.txt', 'keep');

  const res = sandbox.cleanupOldLogFiles(90);
  assert.equal(res.ok, true);
  assert.equal(res.deleted, 1);
  assert.equal(oldFile.isTrashed(), true);
  assert.equal(oldMonth._trashed, true);
  assert.equal(curFile.isTrashed(), false);
  assert.equal(nonLogFile.isTrashed(), false);
  assert.equal(curMonth._trashed, false);
});

test('Code.gs + DriveLogger.gs integration automatically audits login (redacted) and accepts appendClientLogs', () => {
  const {sandbox, drive} = createGasEnv({withCodeGs: true});
  sandbox.sandbox?.setupSuperAdmin?.();
  sandbox.setupSuperAdmin();

  const loginRes = JSON.parse(
    sandbox
      .doPost({
        postData: {
          contents: JSON.stringify({
            action: 'login',
            username: 'v1584553_sp',
            password: 'Admin123@',
          }),
        },
      })
      .getContent(),
  );
  assert.equal(loginRes.ok, true);

  const clientRes = JSON.parse(
    sandbox
      .doPost({
        postData: {
          contents: JSON.stringify({
            action: 'appendClientLogs',
            token: loginRes.data.token,
            logs: [
              {level: 'WARN', action: 'ui:test', message: 'hello from client'},
            ],
          }),
        },
      })
      .getContent(),
  );
  assert.equal(clientRes.ok, true);
  assert.equal(clientRes.data.written, 1);

  const files = drive.readAllJsonlFiles();
  const entries = Object.values(files)
    .join('\n')
    .trim()
    .split('\n')
    .map((l) => JSON.parse(l));

  // Should contain setup/login + client log (NOT appendClientLogs itself!)
  const loginLog = entries.find((e) => e.action === 'POST:login');
  assert.ok(loginLog);
  assert.equal(loginLog.meta.password, '[REDACTED]');
  assert.equal(
    entries.some((e) => e.action === 'POST:appendClientLogs'),
    false,
  );
  assert.ok(
    entries.some((e) => e.source === 'frontend' && e.action === 'ui:test'),
  );
});

// ==================== FRONTEND src/utils/logger.js TESTS ====================

test('Frontend sanitizeLogData mirrors secret redaction, base64 summary, circular & truncation', () => {
  const c = {ok: 1};
  c.self = c;
  const out = sanitizeLogData({
    password: 'abc',
    apiKey: 'xyz',
    token: 'tok',
    fileBase64: 'AAAA',
    c,
    long: 'z'.repeat(1500),
    err: new Error('fail'),
  });
  assert.equal(out.password, '[REDACTED]');
  assert.equal(out.apiKey, '[REDACTED]');
  assert.equal(out.token, '[REDACTED]');
  assert.equal(out.fileBase64, '[BASE64_OMITTED:4_chars]');
  assert.equal(out.c.self, '[Circular]');
  assert.match(out.long, /\[truncated:1500\]$/);
  assert.equal(out.err.message, 'fail');
});

test('Frontend createLogger batches, enforces ring-buffer cap, uses text/plain, requeues on failure & cleans up handlers', async () => {
  const calls = [];
  let shouldFail = false;

  const logger = createLogger({
    endpointUrl: 'https://script.google.com/macros/s/test/exec',
    apiKey: 'k1',
    maxBatchSize: 3,
    maxQueueSize: 5,
    flushIntervalMs: 60000,
    fetchFn: async (_url, init) => {
      calls.push({headers: init.headers, body: JSON.parse(init.body)});
      if (shouldFail) return {ok: false, status: 500};
      return {ok: true};
    },
    getActor: () => ({username: 'u1', role: 'user'}),
    getRoute: () => '/order-packing',
  });

  // Below batch size stays queued
  logger.info('op:open', 'opened', {password: 'hidden'});
  logger.warn('op:warn', 'warned');
  assert.equal(logger.getQueueSize(), 2);
  assert.equal(calls.length, 0);

  // Hitting maxBatchSize=3 triggers auto-flush with text/plain (no CORS preflight)
  logger.error('op:err', 'boom', undefined, new Error('E1'));
  await new Promise((r) => setTimeout(r, 15));
  assert.equal(calls.length, 1);
  assert.equal(calls[0].headers['Content-Type'], 'text/plain;charset=utf-8');
  assert.equal(calls[0].body.action, 'appendClientLogs');
  assert.equal(calls[0].body.logs.length, 3);
  assert.equal(calls[0].body.logs[0].meta.password, '[REDACTED]');

  // Failure requeues without throwing & respects maxQueueSize=5
  shouldFail = true;
  logger.info('f1', '1');
  logger.info('f2', '2');
  const failRes = await logger.flush();
  assert.equal(failRes.ok, false);
  assert.equal(logger.getQueueSize(), 2);

  for (let i = 0; i < 10; i += 1) {
    logger.info(`cap_${i}`, `msg_${i}`);
  }
  assert.ok(logger.getQueueSize() <= 5);

  // Global handlers capture & uninstall cleanly
  const listeners = new Map();
  const fakeWin = {
    addEventListener: (k, fn) => listeners.set(k, fn),
    removeEventListener: (k) => listeners.delete(k),
  };
  const uninstall = logger.installGlobalHandlers(fakeWin);
  assert.ok(listeners.has('error'));
  assert.ok(listeners.has('unhandledrejection'));
  uninstall();
  assert.equal(listeners.has('error'), false);
  assert.equal(listeners.has('unhandledrejection'), false);
  logger.destroy();

  // Apps Script logical failure on HTTP 200 ({ok: false, error}) must requeue & return error
  const gasFailLogger = createLogger({
    endpointUrl: 'https://script.google.com/macros/s/test/exec',
    flushIntervalMs: 60000,
    fetchFn: async () => ({
      ok: true,
      json: async () => ({ok: false, error: 'UNKNOWN_POST_ACTION'}),
    }),
  });
  gasFailLogger.info('test:logical_fail', 'should requeue');
  const logicalRes = await gasFailLogger.flush();
  assert.equal(logicalRes.ok, false);
  assert.match(logicalRes.error, /UNKNOWN_POST_ACTION/);
  assert.equal(gasFailLogger.getQueueSize(), 1);
  gasFailLogger.destroy();

  // Sticky footer layout stays pinned at bottom of viewport on short pages
  const globalCss = readText('src/styles/global.css');
  const layoutCss = readText('src/styles/layout.css');
  assert.match(layoutCss, /\.app-main\s*\{[^}]*min-height:\s*100vh;[^}]*display:\s*flex;[^}]*flex-direction:\s*column;/s);
  assert.match(globalCss, /\.app-footer\s*\{[^}]*margin-top:\s*auto;[^}]*flex-shrink:\s*0;/s);
});

test('Code.gs, OrderPacking.gs, and main.jsx wire logger middleware safely', () => {
  assert.match(
    readText('apps-script/Code.gs'),
    /typeof withAuditLogMiddleware === 'function'/,
  );
  assert.match(
    readText('apps-script/Code.gs'),
    /preAction === 'appendClientLogs'/,
  );
  assert.match(
    readText('apps-script/OrderPacking.gs'),
    /typeof withAuditLogMiddleware === 'function'/,
  );
  assert.match(
    readText('src/main.jsx'),
    /appLogger\.installGlobalHandlers\(\)/,
  );
});
