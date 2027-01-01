import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { createSyncController } from '../src/utils/syncRaceGuard.js';

const rootDir = path.resolve(import.meta.dirname, '..');
const syncSrc = fs.readFileSync(
  path.join(rootDir, 'src/services/orderPackingSync.js'),
  'utf8',
);
const storeSrc = fs.readFileSync(
  path.join(rootDir, 'src/hooks/useOrderPackingStore.js'),
  'utf8',
);
const pageSrc = fs.readFileSync(
  path.join(rootDir, 'src/pages/OrderPackingPage.jsx'),
  'utf8',
);

const delay = (ms) => new Promise((r) => setTimeout(r, ms));

// Mô phỏng đúng state flow của useOrderPackingStore để test race condition thực tế!
function createSimulatedModelStore(mockFetcher) {
  const ctrl = createSyncController();
  const state = {
    activeModelKey: 'P26_CGY4',
    spreadsheetName: '',
    rows: [],
    isSyncing: false,
    syncStatus: 'idle',
    errorsShown: [],
    abortedModels: [],
    appliedHistory: [],
  };

  async function sync(modelKey) {
    const token = ctrl.start(modelKey);
    state.isSyncing = true;
    state.syncStatus = 'syncing';
    try {
      const data = await mockFetcher(modelKey, token.signal, () => {
        state.abortedModels.push(modelKey);
      });
      if (!ctrl.isLatest(token.seq, token.modelKey)) {
        return null;
      }
      state.spreadsheetName = data.spreadsheetName;
      state.rows = data.rows;
      state.syncStatus = 'connected';
      state.appliedHistory.push(modelKey);
      return data;
    } catch (err) {
      if (err?.name === 'AbortError' || !ctrl.isLatest(token.seq, token.modelKey)) {
        return null;
      }
      state.syncStatus = 'error';
      state.errorsShown.push(err.message);
      return null;
    } finally {
      if (ctrl.finish(token.seq)) {
        state.isSyncing = false;
      }
    }
  }

  function switchModel(nextKey) {
    ctrl.cancelActive(nextKey);
    state.activeModelKey = nextKey;
    state.rows = [];
    state.spreadsheetName = '';
    state.isSyncing = true;
    state.syncStatus = 'syncing';
    return sync(nextKey);
  }

  return { state, ctrl, sync, switchModel };
}

test('BASIC: single sequential load populates model data and clears loading state cleanly', async () => {
  const store = createSimulatedModelStore(async (modelKey) => {
    await delay(15);
    return { spreadsheetName: `P26 ${modelKey} Order Packing`, rows: [`row_${modelKey}`] };
  });

  await store.sync('P26_PKK4');
  assert.equal(store.state.spreadsheetName, 'P26 P26_PKK4 Order Packing');
  assert.deepEqual(store.state.rows, ['row_P26_PKK4']);
  assert.equal(store.state.isSyncing, false);
  assert.equal(store.state.syncStatus, 'connected');
  assert.deepEqual(store.state.appliedHistory, ['P26_PKK4']);
});

test('CORE BUG CASE: slow PKK4 response arriving AFTER fast CGY4 switch is DISCARDED (zero flash)', async () => {
  const store = createSimulatedModelStore(async (modelKey, _signal) => {
    // Cố tình bỏ qua signal để mô phỏng trường hợp socket đã nhận xong gói tin cũ đúng lúc user đổi model!
    if (modelKey === 'P26_PKK4') {
      await delay(90);
      return { spreadsheetName: 'P26 PKK4 Order Packing', rows: ['PKK4_371'] };
    }
    await delay(15);
    return { spreadsheetName: 'P26 CGY4 Order Packing', rows: ['CGY4_586'] };
  });

  const pPkk4 = store.sync('P26_PKK4');
  await delay(10);
  const pCgy4 = store.switchModel('P26_CGY4');

  // Ngay lúc chuyển, dữ liệu cũ PKK4 PHẢI đã bị xóa trắng
  assert.deepEqual(store.state.rows, []);
  assert.equal(store.state.spreadsheetName, '');

  await pCgy4;
  assert.equal(store.state.spreadsheetName, 'P26 CGY4 Order Packing');
  assert.deepEqual(store.state.rows, ['CGY4_586']);
  assert.equal(store.state.isSyncing, false);

  // Sau đó request PKK4 cũ mới trả về muộn -> PHẢI bị vứt bỏ hoàn toàn!
  await pPkk4;
  assert.equal(store.state.spreadsheetName, 'P26 CGY4 Order Packing');
  assert.deepEqual(store.state.rows, ['CGY4_586']);
  assert.deepEqual(store.state.appliedHistory, ['P26_CGY4']);
  assert.equal(store.state.errorsShown.length, 0);
});

test('ABORT: switching from PKK4 to CGY4 immediately aborts the in-flight PKK4 AbortSignal', async () => {
  const store = createSimulatedModelStore(
    (modelKey, signal, onAbort) =>
      new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          resolve({ spreadsheetName: modelKey, rows: [modelKey] });
        }, modelKey === 'P26_PKK4' ? 120 : 20);
        signal.addEventListener('abort', () => {
          clearTimeout(timer);
          onAbort();
          const err = new Error('Aborted');
          err.name = 'AbortError';
          reject(err);
        });
      }),
  );

  const p1 = store.sync('P26_PKK4');
  await delay(10);
  const p2 = store.switchModel('P26_CGY4');
  await Promise.all([p1, p2]);

  assert.deepEqual(store.state.abortedModels, ['P26_PKK4']);
  assert.equal(store.state.spreadsheetName, 'P26_CGY4');
  assert.equal(store.state.syncStatus, 'connected');
  assert.equal(store.state.errorsShown.length, 0); // AbortError KHÔNG được hiện toast lỗi!
});

test('ADVANCED: rapid 4-way switching (CGY4 -> PKK4 -> 4CS4 -> CGY4) only commits the final model', async () => {
  const latencies = [110, 75, 45, 20];
  let idx = 0;
  const store = createSimulatedModelStore(async (modelKey) => {
    const ms = latencies[idx++] ?? 20;
    await delay(ms);
    return { spreadsheetName: `SHEET_${modelKey}`, rows: [`DATA_${modelKey}`] };
  });

  const p1 = store.switchModel('P26_CGY4');
  await delay(5);
  const p2 = store.switchModel('P26_PKK4');
  await delay(5);
  const p3 = store.switchModel('P26_4CS4');
  await delay(5);
  const p4 = store.switchModel('P26_CGY4');

  await Promise.all([p1, p2, p3, p4]);
  assert.equal(store.state.spreadsheetName, 'SHEET_P26_CGY4');
  assert.deepEqual(store.state.rows, ['DATA_P26_CGY4']);
  assert.deepEqual(store.state.appliedHistory, ['P26_CGY4']);
  assert.equal(store.state.isSyncing, false);
});

test('ADVANCED: cancelled old request finishing early does NOT turn off isSyncing while new request loads', async () => {
  const ctrl = createSyncController();
  const tokOld = ctrl.start('P26_PKK4');
  const tokNew = ctrl.start('P26_CGY4');

  assert.equal(tokOld.signal.aborted, true);
  assert.equal(tokNew.signal.aborted, false);
  // Old finally runs first -> must return false (keep spinner alive!)
  assert.equal(ctrl.finish(tokOld.seq), false);
  assert.equal(ctrl.getState().hasActiveAbort, true);
  // New finally runs last -> returns true (now safe to hide spinner!)
  assert.equal(ctrl.finish(tokNew.seq), true);
  assert.equal(ctrl.getState().hasActiveAbort, false);
});

test('ADVANCED: stale network error from cancelled old model does NOT flip screen into error state', async () => {
  const store = createSimulatedModelStore(async (modelKey) => {
    if (modelKey === 'P26_PKK4') {
      await delay(60);
      throw new Error('PKK4 network failed');
    }
    await delay(10);
    return { spreadsheetName: 'P26 CGY4 Order Packing', rows: ['CGY4'] };
  });

  const pOld = store.sync('P26_PKK4');
  const pNew = store.switchModel('P26_CGY4');
  await Promise.all([pOld, pNew]);

  assert.equal(store.state.syncStatus, 'connected');
  assert.equal(store.state.errorsShown.length, 0);
  assert.deepEqual(store.state.rows, ['CGY4']);
});

test('DEFENSE-IN-DEPTH: isLatest rejects mismatched modelKey even if seq matches', () => {
  const ctrl = createSyncController();
  const tok = ctrl.start('P26_CGY4');
  assert.equal(ctrl.isLatest(tok.seq, 'P26_CGY4'), true);
  assert.equal(ctrl.isLatest(tok.seq, 'P26_PKK4'), false);
  ctrl.cancelActive('P26_4CS4');
  assert.equal(ctrl.isLatest(tok.seq, 'P26_CGY4'), false);
});

test('REAL WIRING: orderPackingSync forwards signal; store uses createSyncController, strips ...cfg pollution, and avoids double-fetch', () => {
  assert.match(syncSrc, /fetchOrderPackingSheet\(\s*config,\s*\{\s*wantA1 = true,\s*wantPlan = true,\s*signal\s*\}/);
  assert.match(syncSrc, /err\?\.name === 'AbortError'/);

  assert.match(storeSrc, /createSyncController\(\)/);
  assert.match(storeSrc, /syncControllerRef\.current\.isLatest\(token\.seq,\s*token\.modelKey\)/);
  assert.match(storeSrc, /syncControllerRef\.current\.finish\(token\.seq\)/);
  assert.match(storeSrc, /syncControllerRef\.current\.cancelActive\(target\.modelKey\)/);
  // Base syncConfig must NOT spread ...cfg (which leaked PKK4's spreadsheetId & spreadsheetName!)
  const syncedAtBlock = storeSrc.slice(
    storeSrc.indexOf('const syncedAt = new Date().toISOString();'),
    storeSrc.indexOf("setSyncStatus('connected');"),
  );
  assert.doesNotMatch(syncedAtBlock, /\.\.\.cfg/);

  // switchModel must only call syncFromGoogleSheets directly when re-selecting the SAME model (no double-fetch!)
  const switchBlock = storeSrc.slice(
    storeSrc.indexOf('const switchModel = useCallback('),
    storeSrc.indexOf('useEffect(() => {\n    if (!isLiveDb) return;\n    loadModels'),
  );
  assert.match(switchBlock, /if \(isSameModel && isLiveDb\)/);
  assert.match(switchBlock, /spreadsheetName:\s*''/);
  assert.match(pageSrc, /Đang tải dữ liệu \$\{formatModelBadgeLabel\(store\.activeModel\)\}/);
});
