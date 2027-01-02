import {DEFAULT_TEMPLATE_SYNC_CONFIG} from '../config/appConfig';
import {DEFAULT_SYNC_CONFIG, STORAGE_KEYS} from '../constants/storageKeys';
import {buildDefaultSeedData} from '../data/defaultTemplates';

const DB_VERSION = 1;
const STORE_FAMILIES = 'template_families';
const STORE_VERSIONS = 'template_versions';

let activeStorageMode = 'localStorage';
let dbPromise = null;

function stripBinaryForLocalStorage(version) {
  if (!version) return version;
  return {
    ...version,
    rawFile: null,
  };
}

function readLocalFallback() {
  try {
    const rawFamilies = window.localStorage.getItem(
      STORAGE_KEYS.TEMPLATE_FAMILIES_FALLBACK,
    );
    const rawVersions = window.localStorage.getItem(
      STORAGE_KEYS.TEMPLATE_VERSIONS_FALLBACK,
    );
    return {
      families: rawFamilies ? JSON.parse(rawFamilies) : [],
      versions: rawVersions ? JSON.parse(rawVersions) : [],
    };
  } catch {
    return {families: [], versions: []};
  }
}

function writeLocalFallback(families, versions) {
  window.localStorage.setItem(
    STORAGE_KEYS.TEMPLATE_FAMILIES_FALLBACK,
    JSON.stringify(families || []),
  );
  window.localStorage.setItem(
    STORAGE_KEYS.TEMPLATE_VERSIONS_FALLBACK,
    JSON.stringify((versions || []).map(stripBinaryForLocalStorage)),
  );
}

function openIndexedDB() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (typeof window === 'undefined' || !window.indexedDB) {
      reject(new Error('IndexedDB không khả dụng trên trình duyệt này.'));
      return;
    }
    let request;
    try {
      request = window.indexedDB.open(
        STORAGE_KEYS.TEMPLATE_DB_NAME,
        DB_VERSION,
      );
    } catch (error) {
      reject(error);
      return;
    }

    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_FAMILIES)) {
        db.createObjectStore(STORE_FAMILIES, {keyPath: 'familyId'});
      }
      if (!db.objectStoreNames.contains(STORE_VERSIONS)) {
        const store = db.createObjectStore(STORE_VERSIONS, {
          keyPath: 'versionId',
        });
        store.createIndex('familyId', 'familyId', {unique: false});
      }
    };

    request.onsuccess = () => resolve(request.result);
    request.onerror = () =>
      reject(request.error || new Error('Không thể mở IndexedDB.'));
    request.onblocked = () =>
      reject(new Error('IndexedDB đang bị chặn bởi tab khác.'));
  });
  return dbPromise;
}

function idbGetAll(db, storeName) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readonly');
    const req = tx.objectStore(storeName).getAll();
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

function idbPutMany(db, storeName, items, clearFirst = false) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    const store = tx.objectStore(storeName);
    if (clearFirst) store.clear();
    items.forEach((item) => store.put(item));
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () =>
      reject(tx.error || new Error('Giao dịch IndexedDB bị hủy.'));
  });
}

function idbDeleteOne(db, storeName, key) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function initAndLoad() {
  let families = [];
  let versions = [];

  try {
    const db = await openIndexedDB();
    activeStorageMode = 'IndexedDB';
    [families, versions] = await Promise.all([
      idbGetAll(db, STORE_FAMILIES),
      idbGetAll(db, STORE_VERSIONS),
    ]);
  } catch (error) {
    console.warn(
      'IndexedDB không khả dụng, chuyển sang fallback localStorage:',
      error,
    );
    activeStorageMode = 'localStorage';
    dbPromise = null;
    ({families, versions} = readLocalFallback());
  }

  if (families.length === 0 || versions.length === 0) {
    const seeded = buildDefaultSeedData();
    families = seeded.families;
    versions = seeded.versions;
    await replaceAll(families, versions);
  }

  return {
    storageMode: activeStorageMode,
    families,
    versions,
  };
}

export function getStorageMode() {
  return activeStorageMode;
}

export async function saveFamily(family) {
  if (activeStorageMode === 'IndexedDB') {
    const db = await openIndexedDB();
    await idbPutMany(db, STORE_FAMILIES, [family]);
    return;
  }
  const current = readLocalFallback();
  const next = current.families.filter((f) => f.familyId !== family.familyId);
  next.push(family);
  writeLocalFallback(next, current.versions);
}

export async function saveVersion(version) {
  if (activeStorageMode === 'IndexedDB') {
    const db = await openIndexedDB();
    await idbPutMany(db, STORE_VERSIONS, [version]);
    return;
  }
  const current = readLocalFallback();
  const next = current.versions.filter(
    (v) => v.versionId !== version.versionId,
  );
  next.push(stripBinaryForLocalStorage(version));
  writeLocalFallback(current.families, next);
}

export async function deleteVersion(versionId) {
  if (activeStorageMode === 'IndexedDB') {
    const db = await openIndexedDB();
    await idbDeleteOne(db, STORE_VERSIONS, versionId);
    return;
  }
  const current = readLocalFallback();
  const next = current.versions.filter((v) => v.versionId !== versionId);
  writeLocalFallback(current.families, next);
}

export async function deleteFamily(familyId, versionIds = []) {
  if (activeStorageMode === 'IndexedDB') {
    const db = await openIndexedDB();
    await idbDeleteOne(db, STORE_FAMILIES, familyId);
    for (const vid of versionIds) {
      await idbDeleteOne(db, STORE_VERSIONS, vid);
    }
    return;
  }
  const current = readLocalFallback();
  const vSet = new Set(versionIds);
  writeLocalFallback(
    current.families.filter((f) => f.familyId !== familyId),
    current.versions.filter(
      (v) => v.familyId !== familyId && !vSet.has(v.versionId),
    ),
  );
}

export async function saveAll(families, versions) {
  if (activeStorageMode === 'IndexedDB') {
    const db = await openIndexedDB();
    await Promise.all([
      idbPutMany(db, STORE_FAMILIES, families || [], false),
      idbPutMany(db, STORE_VERSIONS, versions || [], false),
    ]);
    return;
  }
  const current = readLocalFallback();
  const famMap = new Map(current.families.map((f) => [f.familyId, f]));
  (families || []).forEach((f) => famMap.set(f.familyId, f));
  const verMap = new Map(current.versions.map((v) => [v.versionId, v]));
  (versions || []).forEach((v) =>
    verMap.set(v.versionId, stripBinaryForLocalStorage(v)),
  );
  writeLocalFallback(Array.from(famMap.values()), Array.from(verMap.values()));
}

export async function replaceAll(families, versions) {
  if (activeStorageMode === 'IndexedDB') {
    const db = await openIndexedDB();
    await Promise.all([
      idbPutMany(db, STORE_FAMILIES, families || [], true),
      idbPutMany(db, STORE_VERSIONS, versions || [], true),
    ]);
    return;
  }
  writeLocalFallback(families || [], versions || []);
}

export function loadSyncConfig() {
  const envDefaults = {
    ...DEFAULT_SYNC_CONFIG,
    webAppUrl: DEFAULT_TEMPLATE_SYNC_CONFIG.webAppUrl || DEFAULT_SYNC_CONFIG.webAppUrl,
    apiKey: DEFAULT_TEMPLATE_SYNC_CONFIG.apiKey || DEFAULT_SYNC_CONFIG.apiKey,
  };
  try {
    const raw = window.localStorage.getItem(STORAGE_KEYS.TEMPLATE_SYNC_CONFIG);
    if (!raw) return envDefaults;
    const parsed = JSON.parse(raw);
    const obj = parsed && typeof parsed === 'object' ? parsed : {};
    return {
      ...envDefaults,
      ...obj,
      webAppUrl: String(obj.webAppUrl || '').trim() || envDefaults.webAppUrl,
      apiKey: String(obj.apiKey || '').trim() || envDefaults.apiKey,
    };
  } catch {
    return envDefaults;
  }
}

export function saveSyncConfig(config) {
  const merged = {
    ...DEFAULT_SYNC_CONFIG,
    ...(config || {}),
  };
  try {
    window.localStorage.setItem(
      STORAGE_KEYS.TEMPLATE_SYNC_CONFIG,
      JSON.stringify(merged),
    );
  } catch {
    // ignore quota errors
  }
  return merged;
}
