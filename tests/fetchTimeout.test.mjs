import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import {
  DEFAULT_TIMEOUT_MESSAGE,
  REQUEST_TIMEOUT_MS,
  fetchWithTimeout,
  isTimeoutError,
} from '../src/utils/fetchWithTimeout.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const srcDir = path.join(rootDir, 'src');

function listSourceFiles(dir) {
  const out = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...listSourceFiles(full));
    } else if (/\.(js|jsx|ts|tsx|mjs)$/.test(entry.name)) {
      out.push(full);
    }
  }
  return out;
}

test('REQUEST_TIMEOUT_MS is exactly 60 seconds (1 minute)', () => {
  assert.equal(REQUEST_TIMEOUT_MS, 60_000);
  assert.match(DEFAULT_TIMEOUT_MESSAGE, /60 giây/);
  assert.match(DEFAULT_TIMEOUT_MESSAGE, /hủy/);
});

test('fetchWithTimeout resolves normally when request finishes before timeout', async () => {
  let receivedSignal = null;
  const mockResponse = { ok: true, json: async () => ({ ok: true }) };
  const result = await fetchWithTimeout(
    'https://example.com/api',
    { method: 'POST' },
    {
      timeoutMs: 200,
      fetchImpl: async (_url, opts) => {
        receivedSignal = opts.signal;
        await new Promise((r) => setTimeout(r, 15));
        return mockResponse;
      },
    },
  );
  assert.equal(result, mockResponse);
  assert.equal(receivedSignal.aborted, false);
});

test('fetchWithTimeout aborts request and throws REQUEST_TIMEOUT when exceeding timeoutMs', async () => {
  let aborted = false;
  await assert.rejects(
    () =>
      fetchWithTimeout(
        'https://example.com/slow',
        { method: 'POST' },
        {
          timeoutMs: 40,
          timeoutMessage: 'Quá 60 giây rồi, đã hủy!',
          fetchImpl: (_url, opts) =>
            new Promise((_resolve, reject) => {
              opts.signal.addEventListener('abort', () => {
                aborted = true;
                reject(opts.signal.reason || new Error('Aborted'));
              });
            }),
        },
      ),
    (err) => {
      assert.equal(isTimeoutError(err), true);
      assert.equal(err.code, 'REQUEST_TIMEOUT');
      assert.equal(err.name, 'TimeoutError');
      assert.equal(err.message, 'Quá 60 giây rồi, đã hủy!');
      return true;
    },
  );
  assert.equal(aborted, true);
});

test('fetchWithTimeout preserves non-timeout network errors without misclassifying them', async () => {
  const networkErr = new TypeError('Failed to fetch');
  await assert.rejects(
    () =>
      fetchWithTimeout(
        'https://example.com/offline',
        { method: 'GET' },
        {
          timeoutMs: 500,
          fetchImpl: async () => {
            throw networkErr;
          },
        },
      ),
    (err) => {
      assert.equal(err, networkErr);
      assert.equal(isTimeoutError(err), false);
      return true;
    },
  );
});

test('fetchWithTimeout forwards external AbortSignal without reporting REQUEST_TIMEOUT', async () => {
  const external = new AbortController();
  const promise = fetchWithTimeout(
    'https://example.com/cancel',
    { method: 'GET', signal: external.signal },
    {
      timeoutMs: 500,
      fetchImpl: (_url, opts) =>
        new Promise((_resolve, reject) => {
          opts.signal.addEventListener('abort', () => {
            const abortErr = new Error('User cancelled');
            abortErr.name = 'AbortError';
            reject(abortErr);
          });
        }),
    },
  );
  setTimeout(() => external.abort(), 15);

  await assert.rejects(
    () => promise,
    (err) => {
      assert.equal(err.name, 'AbortError');
      assert.equal(isTimeoutError(err), false);
      return true;
    },
  );
});

test('fetchWithTimeout handles already-aborted external AbortSignal cleanly', async () => {
  const external = new AbortController();
  external.abort();
  let sawAborted = false;

  await assert.rejects(
    () =>
      fetchWithTimeout(
        'https://example.com/already-aborted',
        { method: 'POST', signal: external.signal },
        {
          timeoutMs: 500,
          fetchImpl: async (_url, opts) => {
            sawAborted = opts.signal.aborted;
            const err = new Error('Aborted');
            err.name = 'AbortError';
            throw err;
          },
        },
      ),
    (err) => {
      assert.equal(isTimeoutError(err), false);
      return true;
    },
  );
  assert.equal(sawAborted, true);
});

test('All raw fetch() calls in src/ go through fetchWithTimeout (none left untimed)', () => {
  const violations = [];
  for (const file of listSourceFiles(srcDir)) {
    const rel = path.relative(rootDir, file).replace(/\\/g, '/');
    if (rel === 'src/utils/fetchWithTimeout.js') continue;
    const code = fs
      .readFileSync(file, 'utf8')
      .replace(/\/\*[\s\S]*?\*\//g, '')
      .replace(/\/\/.*$/gm, '');
    if (/(?<![.\w])fetch\s*\(/.test(code)) {
      violations.push(rel);
    }
  }
  assert.deepEqual(violations, []);
});

test('All 3 sync services import fetchWithTimeout, pass REQUEST_TIMEOUT_MS, and rethrow timeout errors', () => {
  const services = [
    'src/services/orderPackingSync.js',
    'src/services/authService.js',
    'src/services/templateSync.js',
  ];
  for (const rel of services) {
    const content = fs.readFileSync(path.join(rootDir, rel), 'utf8');
    assert.match(content, /from\s+['"]\.\.\/utils\/fetchWithTimeout['"]/, rel);
    const timeoutCalls = content.match(/fetchWithTimeout\s*\(/g) || [];
    assert.equal(timeoutCalls.length, 2, `${rel} should wrap both GET and POST`);
    const rethrows = content.match(/if\s*\(isTimeoutError\(err\)[^)]*\)\s*throw err;/g) || [];
    assert.equal(rethrows.length, 2, `${rel} should rethrow timeout errors in GET and POST`);
    const msRefs = content.match(/timeoutMs:\s*REQUEST_TIMEOUT_MS/g) || [];
    assert.equal(msRefs.length, 2, `${rel} should pass REQUEST_TIMEOUT_MS in GET and POST`);
  }
});
