import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {
  buildBlankSchema,
  cloneSchema,
  normalizeSchemaForRender,
} from '../data/defaultTemplates';
import {
  generateTemplateFamilyId,
  generateTemplateVersionId,
} from '../utils/uuid';
import {
  exportTemplatesBackupJson,
  mergeBackupData,
  parseTemplatesBackupFile,
} from '../services/templateBackup';
import {parseTemplateWorkbook} from '../services/templateExcelParser';
import * as templateStorage from '../services/templateStorage';
import * as templateSync from '../services/templateSync';

function normalizeToken(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

function mergeRemoteIntoLocal(localFamilies, localVersions, remote) {
  const familyMap = new Map(localFamilies.map((f) => [f.familyId, f]));
  const versionMap = new Map(localVersions.map((v) => [v.versionId, v]));
  let changed = false;

  (remote.versions || []).forEach((rv) => {
    const existing = versionMap.get(rv.versionId);
    if (!existing) {
      versionMap.set(rv.versionId, {
        ...rv,
        rawFile: null,
        syncStatus: 'synced',
      });
      changed = true;
    } else if (
      existing.syncStatus !== 'pending' &&
      existing.syncStatus !== 'synced'
    ) {
      versionMap.set(rv.versionId, {
        ...existing,
        ...rv,
        rawFile: existing.rawFile || null,
        syncStatus: 'synced',
      });
      changed = true;
    }
  });

  (remote.families || []).forEach((rf) => {
    const existing = familyMap.get(rf.familyId);
    if (!existing) {
      familyMap.set(rf.familyId, {...rf, syncStatus: 'synced'});
      changed = true;
      return;
    }
    // Preserve local pending changes — never blindly overwrite!
    if (existing.syncStatus === 'pending') return;

    const remoteNewer =
      Number(rf.latestVersion) > Number(existing.latestVersion) ||
      String(rf.updatedAt || '') > String(existing.updatedAt || '') ||
      rf.activeVersionId !== existing.activeVersionId;

    if (remoteNewer) {
      familyMap.set(rf.familyId, {...rf, syncStatus: 'synced'});
      changed = true;
    }
  });

  return {
    families: Array.from(familyMap.values()),
    versions: Array.from(versionMap.values()),
    changed,
  };
}

function hasRemoteUpdates(localFamilies, remoteFamilies) {
  const localMap = new Map(localFamilies.map((f) => [f.familyId, f]));
  return (remoteFamilies || []).some((rf) => {
    const local = localMap.get(rf.familyId);
    if (!local) return true;
    if (local.syncStatus === 'pending') return false;
    return (
      Number(rf.latestVersion) > Number(local.latestVersion) ||
      rf.activeVersionId !== local.activeVersionId ||
      String(rf.updatedAt || '') > String(local.updatedAt || '')
    );
  });
}

export function useTemplateManager(showToast, auth = null) {
  const [isReady, setIsReady] = useState(false);
  const [storageMode, setStorageMode] = useState('IndexedDB');
  const [families, setFamilies] = useState([]);
  const [versions, setVersions] = useState([]);
  const [selectedFamilyId, setSelectedFamilyId] = useState('');
  const [draftPreviewByFamily, setDraftPreviewByFamily] = useState({});
  const [blankPreviewVersionByFamily, setBlankPreviewVersionByFamily] =
    useState({});
  const [syncConfig, setSyncConfig] = useState(() =>
    templateStorage.loadSyncConfig(),
  );
  const [syncBusy, setSyncBusy] = useState(null); // 'test' | 'sync' | null
  const [syncMessage, setSyncMessage] = useState(
    'Chế độ Local-First — tự động lưu trên trình duyệt.',
  );

  const familiesRef = useRef([]);
  const versionsRef = useRef([]);
  const syncConfigRef = useRef(syncConfig);
  familiesRef.current = families;
  versionsRef.current = versions;
  syncConfigRef.current = syncConfig;

  const updateSyncConfig = useCallback((patch) => {
    setSyncConfig((prev) => {
      const next = templateStorage.saveSyncConfig({...prev, ...patch});
      return next;
    });
  }, []);

  // Flow 1: Init from IndexedDB/localStorage + optional background sync
  useEffect(() => {
    let cancelled = false;
    (async () => {
      const loaded = await templateStorage.initAndLoad();
      if (cancelled) return;
      setStorageMode(loaded.storageMode);
      setFamilies(loaded.families);
      setVersions(loaded.versions);
      setSelectedFamilyId(loaded.families[0]?.familyId || '');
      setIsReady(true);

      const cfg = templateStorage.loadSyncConfig();
      if (cfg.webAppUrl && cfg.webAppUrl.trim()) {
        try {
          const meta = await templateSync.getMeta(cfg.webAppUrl, cfg.apiKey);
          if (cancelled) return;
          if (hasRemoteUpdates(loaded.families, meta?.families)) {
            const remote = await templateSync.listAll(
              cfg.webAppUrl,
              cfg.apiKey,
            );
            if (cancelled) return;
            const merged = mergeRemoteIntoLocal(
              loaded.families,
              loaded.versions,
              remote,
            );
            if (merged.changed) {
              await templateStorage.saveAll(merged.families, merged.versions);
              setFamilies(merged.families);
              setVersions(merged.versions);
              const syncedAt = new Date().toISOString();
              updateSyncConfig({lastSyncedAt: syncedAt});
              setSyncMessage('Đã tự động đồng bộ mẫu mới từ Google Sheets.');
              showToast?.('Đã đồng bộ mẫu biên bản mới.');
            }
          }
        } catch (error) {
          console.warn('Đồng bộ nền không thành công:', error);
          if (!cancelled) {
            setSyncMessage(
              `Đang dùng dữ liệu cục bộ (chưa đồng bộ nền: ${error instanceof Error ? error.message : 'lỗi mạng'}).`,
            );
          }
        }
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [showToast, updateSyncConfig]);

  const selectedFamily = useMemo(
    () =>
      families.find((f) => f.familyId === selectedFamilyId) ||
      families[0] ||
      null,
    [families, selectedFamilyId],
  );

  const getVersionsForFamily = useCallback(
    (familyId) =>
      versions
        .filter((v) => v.familyId === familyId)
        .sort((a, b) => Number(b.version) - Number(a.version)),
    [versions],
  );

  const getFamilyById = useCallback(
    (familyId) => families.find((f) => f.familyId === familyId) || null,
    [families],
  );

  const matchFamilyByForwarder = useCallback((forwarderName) => {
    const needle = normalizeToken(forwarderName);
    if (!needle) return familiesRef.current[0] || null;
    const list = familiesRef.current;

    // Exact keyword or familyId/name match first
    const exact = list.find(
      (f) =>
        normalizeToken(f.familyId) === needle ||
        normalizeToken(f.name) === needle ||
        (f.matchKeywords || []).some((kw) => normalizeToken(kw) === needle),
    );
    if (exact) return exact;

    // Substring match against matchKeywords
    const partial = list.find((f) =>
      (f.matchKeywords || []).some((kw) => {
        const k = normalizeToken(kw);
        return k && (needle.includes(k) || k.includes(needle));
      }),
    );
    return partial || list[0] || null;
  }, []);

  const getVersionById = useCallback(
    (versionId) => versions.find((v) => v.versionId === versionId) || null,
    [versions],
  );

  const getSchemaForTrip = useCallback(
    (trip) => {
      if (!trip) return null;
      const family =
        (trip.templateFamilyId && getFamilyById(trip.templateFamilyId)) ||
        matchFamilyByForwarder(trip.forwarder) ||
        families[0];
      if (!family) return null;

      // Unsaved draft preview overrides temporarily
      const draftSchema = draftPreviewByFamily[family.familyId];
      if (draftSchema) {
        return {
          family,
          version: null,
          versions: getVersionsForFamily(family.familyId),
          selectedVersionId: trip.templateVersionId || family.activeVersionId,
          isDraftPreview: true,
          renderLayout: normalizeSchemaForRender(
            draftSchema,
            draftSchema.formType || family.familyId,
          ),
        };
      }

      const famVersions = getVersionsForFamily(family.familyId);
      const requestedVersionId = trip.isBlank
        ? blankPreviewVersionByFamily[family.familyId] || family.activeVersionId
        : trip.templateVersionId || family.activeVersionId;

      const versionObj =
        famVersions.find((v) => v.versionId === requestedVersionId) ||
        famVersions.find((v) => v.versionId === family.activeVersionId) ||
        famVersions[0] ||
        null;

      return {
        family,
        version: versionObj,
        versions: famVersions,
        selectedVersionId: versionObj?.versionId || family.activeVersionId,
        isDraftPreview: false,
        renderLayout: versionObj
          ? normalizeSchemaForRender(
              versionObj.schema,
              versionObj.schema?.formType || family.familyId,
            )
          : null,
      };
    },
    [
      blankPreviewVersionByFamily,
      draftPreviewByFamily,
      families,
      getFamilyById,
      getVersionsForFamily,
      matchFamilyByForwarder,
    ],
  );

  // Flow 2: Create new family (UUID prevents collisions when multiple users create concurrently)
  const createFamily = useCallback(
    async (customName = '') => {
      const displayName =
        String(customName || '').trim() || `Hãng mới ${families.length + 1}`;
      const familyId = generateTemplateFamilyId();
      const versionId = generateTemplateVersionId();
      const nowIso = new Date().toISOString();
      const hasRemote = Boolean(syncConfigRef.current.webAppUrl?.trim());
      const status = hasRemote ? 'pending' : 'local';
      const defaultAuthor =
        auth?.user?.displayName ||
        auth?.user?.username ||
        syncConfigRef.current.defaultAuthor ||
        'Admin';
      const defaultEmail = String(auth?.user?.email || '').trim();

      const newFamily = {
        familyId,
        name: displayName,
        matchKeywords: [displayName.toLowerCase()],
        activeVersionId: versionId,
        latestVersion: 1,
        updatedAt: nowIso,
        syncStatus: status,
      };
      const newVersion = {
        versionId,
        familyId,
        version: 1,
        sourceType: 'manual_edit',
        changeNote: 'Tạo mẫu mới',
        createdBy: defaultAuthor,
        createdByEmail: defaultEmail,
        createdAt: nowIso,
        schema: buildBlankSchema(displayName),
        rawFileUrl: '',
        rawFile: null,
        syncStatus: status,
      };

      await Promise.all([
        templateStorage.saveFamily(newFamily),
        templateStorage.saveVersion(newVersion),
      ]);
      setFamilies((prev) => [newFamily, ...prev]);
      setVersions((prev) => [newVersion, ...prev]);
      setSelectedFamilyId(familyId);
      showToast?.(`Đã tạo mẫu mới "${displayName}" (${storageMode}).`);
      return newFamily;
    },
    [auth?.user?.displayName, auth?.user?.email, auth?.user?.username, families.length, showToast, storageMode],
  );

  // Flow 2b: Atomically create a brand-new family with its FIRST real v1 (no garbage placeholder v1)
  const createFamilyWithVersion = useCallback(
    async ({
      name,
      matchKeywords,
      schema,
      changeNote,
      createdBy,
      createdByEmail,
      sourceType = 'manual_edit',
      rawFile = null,
    }) => {
      const trimmedName = String(name || schema?.displayForwarder || '').trim();
      const trimmedNote = String(changeNote || '').trim();
      if (!trimmedName) {
        return {ok: false, error: 'Tên hãng hiển thị không được để trống.'};
      }
      if (!Array.isArray(schema?.columns) || schema.columns.length === 0) {
        return {ok: false, error: 'Cần ít nhất 1 cột trong bảng hàng hóa.'};
      }
      if (!trimmedNote) {
        return {
          ok: false,
          error: 'Vui lòng nhập Ghi chú thay đổi trước khi lưu.',
        };
      }

      const keywords = Array.isArray(matchKeywords)
        ? matchKeywords.map((k) => k.trim()).filter(Boolean)
        : String(matchKeywords || '')
            .split(',')
            .map((k) => k.trim())
            .filter(Boolean);

      const familyId = generateTemplateFamilyId();
      const versionId = generateTemplateVersionId();
      const nowIso = new Date().toISOString();
      const cfg = syncConfigRef.current;
      const hasRemote = Boolean(cfg.webAppUrl?.trim());
      const initialStatus = hasRemote ? 'pending' : 'local';
      const resolvedAuthor = String(
        createdBy ||
          auth?.user?.displayName ||
          auth?.user?.username ||
          cfg.defaultAuthor ||
          'Admin',
      ).trim();
      const resolvedEmail = String(
        createdByEmail || auth?.user?.email || '',
      ).trim();

      const newFamily = {
        familyId,
        name: trimmedName,
        matchKeywords:
          keywords.length > 0 ? keywords : [trimmedName.toLowerCase()],
        activeVersionId: versionId,
        latestVersion: 1,
        updatedAt: nowIso,
        syncStatus: initialStatus,
      };
      const newVersion = {
        versionId,
        familyId,
        version: 1,
        sourceType,
        changeNote: trimmedNote,
        createdBy: resolvedAuthor,
        createdByEmail: resolvedEmail,
        createdAt: nowIso,
        schema: cloneSchema(schema),
        rawFileUrl: '',
        rawFile,
        syncStatus: initialStatus,
      };

      await Promise.all([
        templateStorage.saveFamily(newFamily),
        templateStorage.saveVersion(newVersion),
      ]);
      setFamilies((prev) => [newFamily, ...prev]);
      setVersions((prev) => [newVersion, ...prev]);
      setSelectedFamilyId(familyId);
      setBlankPreviewVersionByFamily((prev) => ({
        ...prev,
        [familyId]: versionId,
      }));
      if (createdBy && String(createdBy).trim() !== cfg.defaultAuthor) {
        updateSyncConfig({defaultAuthor: String(createdBy).trim()});
      }

      showToast?.(
        `Đã tạo "${trimmedName}" v1 (${storageMode}${hasRemote ? ' · đang đồng bộ...' : ''}).`,
      );

      if (hasRemote) {
        try {
          const remoteRes = await templateSync.createVersion(
            cfg.webAppUrl,
            cfg.apiKey,
            {
              familyId,
              versionId,
              version: 1,
              name: newFamily.name,
              matchKeywords: newFamily.matchKeywords,
              sourceType,
              changeNote: trimmedNote,
              createdBy: newVersion.createdBy,
              createdByEmail: newVersion.createdByEmail,
              schema: newVersion.schema,
              setActive: true,
              rawFile,
            },
          );
          const serverVersion = {
            ...remoteRes.version,
            rawFile,
            syncStatus: 'synced',
          };
          const serverFamily = {
            ...remoteRes.family,
            syncStatus: 'synced',
          };
          if (serverVersion.versionId !== versionId) {
            await templateStorage.deleteVersion(versionId);
          }
          await Promise.all([
            templateStorage.saveFamily(serverFamily),
            templateStorage.saveVersion(serverVersion),
          ]);
          setFamilies((prev) =>
            prev.map((f) => (f.familyId === familyId ? serverFamily : f)),
          );
          setVersions((prev) => [
            serverVersion,
            ...prev.filter(
              (v) =>
                v.versionId !== versionId &&
                v.versionId !== serverVersion.versionId,
            ),
          ]);
          setBlankPreviewVersionByFamily((prev) => ({
            ...prev,
            [familyId]: serverFamily.activeVersionId,
          }));
          updateSyncConfig({lastSyncedAt: new Date().toISOString()});
          if (remoteRes?.rawFileError) {
            setSyncMessage(
              `Đã đồng bộ ${serverFamily.name} v${serverVersion.version}, nhưng lưu file gốc lên Drive lỗi: ${remoteRes.rawFileError}`,
            );
            showToast?.(
              `Đã đồng bộ "${serverFamily.name}" v${serverVersion.version}, nhưng chưa lưu được file Excel gốc lên Drive.`,
            );
          } else {
            setSyncMessage(
              `Đã tạo & đồng bộ "${serverFamily.name}" v${serverVersion.version} lên Google Sheets.`,
            );
            showToast?.(
              `Đã tạo & đồng bộ "${serverFamily.name}" v${serverVersion.version} lên Google Sheets.`,
            );
          }
          return {ok: true, family: serverFamily, version: serverVersion};
        } catch (error) {
          const msg = error instanceof Error ? error.message : 'Lỗi mạng';
          setSyncMessage(
            `Đã tạo cục bộ v1 nhưng chưa đẩy được lên Sheets: ${msg}`,
          );
          showToast?.(`Đã tạo cục bộ v1 (chờ đồng bộ): ${msg}`);
        }
      }

      return {ok: true, family: newFamily, version: newVersion};
    },
    [
      auth?.user?.displayName,
      auth?.user?.email,
      auth?.user?.username,
      showToast,
      storageMode,
      updateSyncConfig,
    ],
  );

  const duplicateFamily = useCallback(
    async (sourceFamilyId) => {
      const source = families.find((f) => f.familyId === sourceFamilyId);
      if (!source) return null;
      const sourceVersion =
        versions.find((v) => v.versionId === source.activeVersionId) ||
        getVersionsForFamily(sourceFamilyId)[0];
      if (!sourceVersion) return null;

      const copyName = `${source.name} (Bản sao)`;
      const familyId = generateTemplateFamilyId();
      const versionId = generateTemplateVersionId();
      const nowIso = new Date().toISOString();
      const cfg = syncConfigRef.current;
      const hasRemote = Boolean(cfg.webAppUrl?.trim());
      const status = hasRemote ? 'pending' : 'local';
      const defaultAuthor =
        auth?.user?.displayName ||
        auth?.user?.username ||
        cfg.defaultAuthor ||
        'Admin';
      const defaultEmail = String(auth?.user?.email || '').trim();
      const copiedSchema = cloneSchema(sourceVersion.schema);
      copiedSchema.displayForwarder = copyName;
      copiedSchema.signatureCarrier = copyName;

      const newFamily = {
        familyId,
        name: copyName,
        matchKeywords: [copyName.toLowerCase()],
        activeVersionId: versionId,
        latestVersion: 1,
        updatedAt: nowIso,
        syncStatus: status,
      };
      const newVersion = {
        versionId,
        familyId,
        version: 1,
        sourceType: 'manual_edit',
        changeNote: `Nhân bản từ ${source.name} v${sourceVersion.version}`,
        createdBy: defaultAuthor,
        createdByEmail: defaultEmail,
        createdAt: nowIso,
        schema: copiedSchema,
        rawFileUrl: '',
        rawFile: null,
        syncStatus: status,
      };

      await Promise.all([
        templateStorage.saveFamily(newFamily),
        templateStorage.saveVersion(newVersion),
      ]);
      setFamilies((prev) => {
        const idx = prev.findIndex((f) => f.familyId === sourceFamilyId);
        const next = [...prev];
        next.splice(idx + 1, 0, newFamily);
        return next;
      });
      setVersions((prev) => [newVersion, ...prev]);
      setSelectedFamilyId(familyId);

      if (!hasRemote) {
        showToast?.(`Đã nhân bản "${source.name}" thành "${copyName}".`);
        return newFamily;
      }

      // Immediately sync the duplicated template to Google Sheets
      showToast?.(
        `Đã nhân bản "${copyName}" — đang đồng bộ lên Google Sheets...`,
      );
      try {
        const remoteRes = await templateSync.createVersion(
          cfg.webAppUrl,
          cfg.apiKey,
          {
            familyId,
            versionId,
            version: 1,
            name: newFamily.name,
            matchKeywords: newFamily.matchKeywords,
            sourceType: newVersion.sourceType,
            changeNote: newVersion.changeNote,
            createdBy: newVersion.createdBy,
            createdByEmail: newVersion.createdByEmail,
            schema: newVersion.schema,
            setActive: true,
          },
        );
        const serverFamily = {...remoteRes.family, syncStatus: 'synced'};
        const serverVersion = {
          ...remoteRes.version,
          rawFile: null,
          syncStatus: 'synced',
        };
        if (serverVersion.versionId !== versionId) {
          await templateStorage.deleteVersion(versionId);
        }
        await Promise.all([
          templateStorage.saveFamily(serverFamily),
          templateStorage.saveVersion(serverVersion),
        ]);
        setFamilies((prev) =>
          prev.map((f) => (f.familyId === familyId ? serverFamily : f)),
        );
        setVersions((prev) => [
          serverVersion,
          ...prev.filter(
            (v) =>
              v.versionId !== versionId &&
              v.versionId !== serverVersion.versionId,
          ),
        ]);
        updateSyncConfig({lastSyncedAt: new Date().toISOString()});
        setSyncMessage(`Đã nhân bản & đồng bộ "${copyName}" lên Google Sheets.`);
        showToast?.(`Đã nhân bản & đồng bộ "${copyName}" lên Google Sheets.`);
        return serverFamily;
      } catch (error) {
        const msg = error instanceof Error ? error.message : 'lỗi mạng';
        setSyncMessage(
          `Đã nhân bản cục bộ; chưa đồng bộ được "${copyName}" lên Sheets (${msg}).`,
        );
        showToast?.(
          `Đã nhân bản cục bộ; chưa đồng bộ được lên Sheets (${msg}).`,
        );
        return newFamily;
      }
    },
    [
      auth?.user?.displayName,
      auth?.user?.email,
      auth?.user?.username,
      families,
      getVersionsForFamily,
      showToast,
      updateSyncConfig,
      versions,
    ],
  );

  const removeFamily = useCallback(
    async (familyId) => {
      if (!auth?.isAdmin || !auth?.token) {
        showToast?.(
          'Chỉ tài khoản Admin đã đăng nhập mới có quyền xóa mẫu biên bản.',
        );
        return false;
      }
      if (familiesRef.current.length <= 1) {
        showToast?.('Cần giữ lại ít nhất 1 mẫu biên bản.');
        return false;
      }
      const target = familiesRef.current.find((f) => f.familyId === familyId);
      if (!target) return false;
      const relatedVersionIds = versionsRef.current
        .filter((v) => v.familyId === familyId)
        .map((v) => v.versionId);

      await templateStorage.deleteFamily(familyId, relatedVersionIds);
      const nextFamilies = familiesRef.current.filter(
        (f) => f.familyId !== familyId,
      );
      setFamilies(nextFamilies);
      setVersions((prev) => prev.filter((v) => v.familyId !== familyId));
      setDraftPreviewByFamily((prev) => {
        const next = {...prev};
        delete next[familyId];
        return next;
      });
      if (selectedFamilyId === familyId) {
        setSelectedFamilyId(nextFamilies[0]?.familyId || '');
      }
      showToast?.(`Đã xóa mẫu "${target.name}" khỏi ${storageMode}.`);

      const cfg = syncConfigRef.current;
      if (cfg.webAppUrl?.trim()) {
        try {
          await templateSync.deleteFamily(
            cfg.webAppUrl,
            cfg.apiKey,
            familyId,
            auth.token,
          );
          updateSyncConfig({lastSyncedAt: new Date().toISOString()});
          setSyncMessage(`Đã xóa mẫu "${target.name}" trên cả Google Sheets.`);
        } catch (error) {
          const msg = error instanceof Error ? error.message : 'lỗi mạng';
          setSyncMessage(
            `Đã xóa cục bộ nhưng chưa xóa được trên Sheets: ${msg}`,
          );
          showToast?.(`Đã xóa cục bộ; chưa xóa được trên Sheets (${msg}).`);
        }
      }
      return true;
    },
    [
      auth?.isAdmin,
      auth?.token,
      selectedFamilyId,
      showToast,
      storageMode,
      updateSyncConfig,
    ],
  );

  const removeVersion = useCallback(
    async (familyId, versionId) => {
      if (!auth?.isAdmin || !auth?.token) {
        showToast?.(
          'Chỉ tài khoản Admin đã đăng nhập mới có quyền xóa phiên bản.',
        );
        return false;
      }
      const targetFamily = familiesRef.current.find(
        (f) => f.familyId === familyId,
      );
      if (!targetFamily) return false;

      const familyVers = versionsRef.current
        .filter((v) => v.familyId === familyId)
        .sort((a, b) => {
          const dv = (Number(b.version) || 0) - (Number(a.version) || 0);
          if (dv !== 0) return dv;
          return String(b.createdAt || '').localeCompare(
            String(a.createdAt || ''),
          );
        });
      const targetVer = familyVers.find((v) => v.versionId === versionId);
      if (!targetVer) return false;
      if (familyVers.length <= 1) {
        showToast?.(
          'Không thể xóa phiên bản duy nhất còn lại của mẫu biên bản.',
        );
        return false;
      }

      const remaining = familyVers.filter((v) => v.versionId !== versionId);
      const wasActive = targetFamily.activeVersionId === versionId;
      const nextActiveVersionId = wasActive
        ? remaining[0].versionId
        : targetFamily.activeVersionId;
      const nextLatestVersion = Number(remaining[0].version) || 1;
      const nowIso = new Date().toISOString();
      const cfg = syncConfigRef.current;
      const hasRemote = Boolean(cfg.webAppUrl?.trim());

      const updatedFamily = {
        ...targetFamily,
        activeVersionId: nextActiveVersionId,
        latestVersion: nextLatestVersion,
        updatedAt: nowIso,
        syncStatus: hasRemote ? 'pending' : 'local',
      };

      await Promise.all([
        templateStorage.deleteVersion(versionId),
        templateStorage.saveFamily(updatedFamily),
      ]);
      setVersions((prev) => prev.filter((v) => v.versionId !== versionId));
      setFamilies((prev) =>
        prev.map((f) => (f.familyId === familyId ? updatedFamily : f)),
      );
      if (wasActive) {
        setBlankPreviewVersionByFamily((prev) => ({
          ...prev,
          [familyId]: nextActiveVersionId,
        }));
      }
      showToast?.(
        `Đã xóa v${targetVer.version} của "${targetFamily.name}"${wasActive ? ` (tự chuyển về v${remaining[0].version})` : ''}.`,
      );

      if (hasRemote) {
        try {
          const remoteRes = await templateSync.deleteVersion(
            cfg.webAppUrl,
            cfg.apiKey,
            familyId,
            versionId,
            auth.token,
          );
          const syncedFamily = {
            ...updatedFamily,
            activeVersionId:
              remoteRes?.activeVersionId || nextActiveVersionId,
            latestVersion:
              Number(remoteRes?.latestVersion) || nextLatestVersion,
            updatedAt: remoteRes?.updatedAt || nowIso,
            syncStatus: 'synced',
          };
          await templateStorage.saveFamily(syncedFamily);
          setFamilies((prev) =>
            prev.map((f) => (f.familyId === familyId ? syncedFamily : f)),
          );
          if (wasActive) {
            setBlankPreviewVersionByFamily((prev) => ({
              ...prev,
              [familyId]: syncedFamily.activeVersionId,
            }));
          }
          updateSyncConfig({lastSyncedAt: new Date().toISOString()});
          setSyncMessage(
            `Đã xóa v${targetVer.version} của "${targetFamily.name}" trên cả Google Sheets.`,
          );
        } catch (error) {
          const msg = error instanceof Error ? error.message : 'lỗi mạng';
          setSyncMessage(
            `Đã xóa v${targetVer.version} cục bộ nhưng chưa xóa được trên Sheets: ${msg}`,
          );
          showToast?.(
            `Đã xóa cục bộ; chưa xóa được phiên bản trên Sheets (${msg}).`,
          );
        }
      }
      return true;
    },
    [auth?.isAdmin, auth?.token, showToast, updateSyncConfig],
  );

  // Flow 2: Save manual edit or uploaded Excel as immutable v(N+1)
  const saveNewVersion = useCallback(
    async ({
      familyId,
      name,
      matchKeywords,
      schema,
      changeNote,
      createdBy,
      createdByEmail,
      sourceType = 'manual_edit',
      rawFile = null,
    }) => {
      const target = familiesRef.current.find((f) => f.familyId === familyId);
      if (!target) return {ok: false, error: 'Không tìm thấy nhóm mẫu.'};

      const trimmedName = String(name || schema?.displayForwarder || '').trim();
      const trimmedNote = String(changeNote || '').trim();
      if (!trimmedName) {
        return {ok: false, error: 'Tên hãng hiển thị không được để trống.'};
      }
      if (!Array.isArray(schema?.columns) || schema.columns.length === 0) {
        return {ok: false, error: 'Cần ít nhất 1 cột trong bảng hàng hóa.'};
      }
      if (!trimmedNote) {
        return {
          ok: false,
          error: 'Vui lòng nhập Ghi chú thay đổi trước khi lưu.',
        };
      }

      const keywords = Array.isArray(matchKeywords)
        ? matchKeywords.map((k) => k.trim()).filter(Boolean)
        : String(matchKeywords || '')
            .split(',')
            .map((k) => k.trim())
            .filter(Boolean);

      const famVers = versionsRef.current.filter(
        (v) => v.familyId === familyId,
      );
      const maxVer = famVers.reduce(
        (m, v) => Math.max(m, Number(v.version) || 0),
        Number(target.latestVersion) || 0,
      );
      const nextVersion = maxVer + 1;
      const versionId = generateTemplateVersionId();
      const nowIso = new Date().toISOString();
      const cfg = syncConfigRef.current;
      const hasRemote = Boolean(cfg.webAppUrl?.trim());
      const initialStatus = hasRemote ? 'pending' : 'local';
      const resolvedAuthor = String(
        createdBy ||
          auth?.user?.displayName ||
          auth?.user?.username ||
          cfg.defaultAuthor ||
          'Admin',
      ).trim();
      const resolvedEmail = String(
        createdByEmail || auth?.user?.email || '',
      ).trim();

      const optimisticVersion = {
        versionId,
        familyId,
        version: nextVersion,
        sourceType,
        changeNote: trimmedNote,
        createdBy: resolvedAuthor,
        createdByEmail: resolvedEmail,
        createdAt: nowIso,
        schema: cloneSchema(schema),
        rawFileUrl: '',
        rawFile,
        syncStatus: initialStatus,
      };
      const optimisticFamily = {
        ...target,
        name: trimmedName,
        matchKeywords:
          keywords.length > 0 ? keywords : [trimmedName.toLowerCase()],
        activeVersionId: versionId,
        latestVersion: nextVersion,
        updatedAt: nowIso,
        syncStatus: initialStatus,
      };

      // Optimistic Local Save
      await Promise.all([
        templateStorage.saveFamily(optimisticFamily),
        templateStorage.saveVersion(optimisticVersion),
      ]);
      setFamilies((prev) =>
        prev.map((f) => (f.familyId === familyId ? optimisticFamily : f)),
      );
      setVersions((prev) => [optimisticVersion, ...prev]);
      setDraftPreviewByFamily((prev) => {
        const next = {...prev};
        delete next[familyId];
        return next;
      });
      setBlankPreviewVersionByFamily((prev) => ({
        ...prev,
        [familyId]: versionId,
      }));
      if (createdBy && String(createdBy).trim() !== cfg.defaultAuthor) {
        updateSyncConfig({defaultAuthor: String(createdBy).trim()});
      }

      showToast?.(
        `Đã lưu v${nextVersion} cho "${trimmedName}" (${storageMode}${hasRemote ? ' · đang đồng bộ...' : ''}).`,
      );

      // Background Sync Remote if configured
      if (hasRemote) {
        try {
          const remoteRes = await templateSync.createVersion(
            cfg.webAppUrl,
            cfg.apiKey,
            {
              familyId,
              versionId,
              version: nextVersion,
              name: optimisticFamily.name,
              matchKeywords: optimisticFamily.matchKeywords,
              sourceType,
              changeNote: trimmedNote,
              createdBy: optimisticVersion.createdBy,
              createdByEmail: optimisticVersion.createdByEmail,
              schema: optimisticVersion.schema,
              setActive: true,
              rawFile,
            },
          );
          const serverVersion = {
            ...remoteRes.version,
            rawFile,
            syncStatus: 'synced',
          };
          const serverFamily = {
            ...remoteRes.family,
            syncStatus: 'synced',
          };

          if (serverVersion.versionId !== versionId) {
            await templateStorage.deleteVersion(versionId);
          }
          await Promise.all([
            templateStorage.saveFamily(serverFamily),
            templateStorage.saveVersion(serverVersion),
          ]);
          setFamilies((prev) =>
            prev.map((f) => (f.familyId === familyId ? serverFamily : f)),
          );
          setVersions((prev) => [
            serverVersion,
            ...prev.filter(
              (v) =>
                v.versionId !== versionId &&
                v.versionId !== serverVersion.versionId,
            ),
          ]);
          setBlankPreviewVersionByFamily((prev) => ({
            ...prev,
            [familyId]: serverFamily.activeVersionId,
          }));
          updateSyncConfig({lastSyncedAt: new Date().toISOString()});
          if (remoteRes?.rawFileError) {
            setSyncMessage(
              `Đã đồng bộ ${serverFamily.name} v${serverVersion.version}, nhưng lưu file gốc lên Drive lỗi: ${remoteRes.rawFileError}`,
            );
            showToast?.(
              `Đã đồng bộ schema v${serverVersion.version}, nhưng chưa lưu được file Excel gốc lên Drive.`,
            );
          } else {
            setSyncMessage(
              `Đã đồng bộ ${serverFamily.name} v${serverVersion.version} lên Google Sheets.`,
            );
            showToast?.(
              `Đã đồng bộ "${serverFamily.name}" v${serverVersion.version} lên Google Sheets.`,
            );
          }
        } catch (error) {
          const msg = error instanceof Error ? error.message : 'Lỗi mạng';
          setSyncMessage(
            `Lưu cục bộ thành công nhưng chưa đẩy được lên Sheets: ${msg}`,
          );
          showToast?.(`Đã lưu cục bộ (chờ đồng bộ): ${msg}`);
        }
      }

      return {ok: true, version: optimisticVersion, family: optimisticFamily};
    },
    [showToast, storageMode, updateSyncConfig],
  );

  // Flow 3: Real Excel template parser (ExcelJS for .xlsx/.xlsm, xlsx fallback for .xls)
  const parseExcelTemplate = useCallback(async (file) => {
    const buffer = await file.arrayBuffer();
    const result = await parseTemplateWorkbook(buffer.slice(0), file.name);
    return {
      ...result,
      rawFile: {
        fileName: file.name,
        mimeType:
          file.type ||
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buffer,
      },
    };
  }, []);

  // Flow 4: Global Rollback
  const restoreVersion = useCallback(
    async (familyId, versionId) => {
      const target = familiesRef.current.find((f) => f.familyId === familyId);
      const targetVer = versionsRef.current.find(
        (v) => v.versionId === versionId,
      );
      if (!target || !targetVer) return;

      const cfg = syncConfigRef.current;
      const hasRemote = Boolean(cfg.webAppUrl?.trim());
      const updatedFamily = {
        ...target,
        activeVersionId: versionId,
        updatedAt: new Date().toISOString(),
        syncStatus: hasRemote ? 'pending' : 'local',
      };

      await templateStorage.saveFamily(updatedFamily);
      setFamilies((prev) =>
        prev.map((f) => (f.familyId === familyId ? updatedFamily : f)),
      );
      setDraftPreviewByFamily((prev) => {
        const next = {...prev};
        delete next[familyId];
        return next;
      });
      setBlankPreviewVersionByFamily((prev) => ({
        ...prev,
        [familyId]: versionId,
      }));
      showToast?.(
        `Đã chuyển "${target.name}" sang dùng lại phiên bản v${targetVer.version}.`,
      );

      if (hasRemote) {
        try {
          await templateSync.setActiveVersion(
            cfg.webAppUrl,
            cfg.apiKey,
            familyId,
            versionId,
          );
          const syncedFamily = {...updatedFamily, syncStatus: 'synced'};
          await templateStorage.saveFamily(syncedFamily);
          setFamilies((prev) =>
            prev.map((f) => (f.familyId === familyId ? syncedFamily : f)),
          );
          updateSyncConfig({lastSyncedAt: new Date().toISOString()});
        } catch (error) {
          showToast?.(
            `Đã rollback cục bộ; chờ đồng bộ lên Sheets (${error instanceof Error ? error.message : 'lỗi mạng'}).`,
          );
        }
      }
    },
    [showToast, updateSyncConfig],
  );

  const applyDraftPreview = useCallback(
    (familyId, draftSchema) => {
      setDraftPreviewByFamily((prev) => ({
        ...prev,
        [familyId]: cloneSchema(draftSchema),
      }));
      showToast?.(
        'Đã áp dụng bản nháp lên khung biên bản ngoài màn hình chính.',
      );
    },
    [showToast],
  );

  const setBlankPreviewVersion = useCallback((familyId, versionId) => {
    setDraftPreviewByFamily((prev) => {
      if (!prev[familyId]) return prev;
      const next = {...prev};
      delete next[familyId];
      return next;
    });
    setBlankPreviewVersionByFamily((prev) => ({
      ...prev,
      [familyId]: versionId,
    }));
  }, []);

  // Flow 5: Test connection & Full Sync
  const testConnection = useCallback(async () => {
    if (syncBusy) return;
    setSyncBusy('test');
    try {
      const cfg = syncConfigRef.current;
      const data = await templateSync.ping(cfg.webAppUrl, cfg.apiKey);
      const timeLabel = data.serverTime
        ? new Date(data.serverTime).toLocaleString('vi-VN')
        : 'OK';
      const msg = `Kết nối thành công tới "${data.spreadsheetName}" (${data.familiesCount} hãng, ${data.versionsCount} phiên bản) · Giờ server: ${timeLabel}.`;
      setSyncMessage(msg);
      showToast?.('Kết nối Google Sheets thành công.');
    } catch (error) {
      const msg = `Lỗi kết nối: ${error instanceof Error ? error.message : 'Không xác định.'}`;
      setSyncMessage(msg);
      showToast?.(msg);
    } finally {
      setSyncBusy(null);
    }
  }, [showToast, syncBusy]);

  const syncNow = useCallback(async () => {
    if (syncBusy) return;
    const cfg = syncConfigRef.current;
    if (!cfg.webAppUrl?.trim()) {
      const msg = 'Vui lòng nhập Web App URL trước khi đồng bộ.';
      setSyncMessage(msg);
      showToast?.(msg);
      return;
    }

    setSyncBusy('sync');
    try {
      // Step 1: Check remote meta
      const meta = await templateSync.getMeta(cfg.webAppUrl, cfg.apiKey);
      let justSeeded = false;
      if (!meta.families || meta.families.length === 0) {
        const seedRes = await templateSync.seedDefaults(
          cfg.webAppUrl,
          cfg.apiKey,
          familiesRef.current,
          versionsRef.current,
        );
        justSeeded = Boolean(seedRes?.seeded);
      }

      // Step 2: Push local pending versions (skip when remote was just seeded with all local data)
      if (!justSeeded) {
        const pendingVersions = versionsRef.current.filter(
          (v) => v.syncStatus === 'pending',
        );
        for (const pv of pendingVersions) {
          const fam = familiesRef.current.find(
            (f) => f.familyId === pv.familyId,
          );
          if (!fam) continue;
          await templateSync.createVersion(cfg.webAppUrl, cfg.apiKey, {
            familyId: fam.familyId,
            versionId: pv.versionId,
            name: fam.name,
            matchKeywords: fam.matchKeywords,
            sourceType: pv.sourceType,
            changeNote: pv.changeNote,
            createdBy: pv.createdBy,
            createdByEmail: pv.createdByEmail || '',
            schema: pv.schema,
            setActive: fam.activeVersionId === pv.versionId,
            rawFile: pv.rawFile,
          });
        }
      }

      // Step 3: Pull & merge full remote
      const remote = await templateSync.listAll(cfg.webAppUrl, cfg.apiKey);
      const localFamiliesCleaned = familiesRef.current.map((f) => ({
        ...f,
        syncStatus: 'synced',
      }));
      const localVersionsCleaned = versionsRef.current.map((v) => ({
        ...v,
        syncStatus: 'synced',
      }));
      const merged = mergeRemoteIntoLocal(
        localFamiliesCleaned,
        localVersionsCleaned,
        remote,
      );

      await templateStorage.saveAll(merged.families, merged.versions);
      setFamilies(merged.families);
      setVersions(merged.versions);

      const syncedAt = new Date().toISOString();
      updateSyncConfig({lastSyncedAt: syncedAt});
      const msg = `Đồng bộ hoàn tất (${merged.families.length} hãng, ${merged.versions.length} phiên bản).`;
      setSyncMessage(msg);
      showToast?.(msg);
    } catch (error) {
      const msg = `Đồng bộ thất bại: ${error instanceof Error ? error.message : 'Lỗi mạng.'}`;
      setSyncMessage(msg);
      showToast?.(msg);
    } finally {
      setSyncBusy(null);
    }
  }, [showToast, syncBusy, updateSyncConfig]);

  // Flow 5: Offline JSON backup export / import
  const exportBackup = useCallback(() => {
    const fileName = exportTemplatesBackupJson(
      familiesRef.current,
      versionsRef.current,
    );
    showToast?.(`Đã xuất sao lưu: ${fileName}`);
  }, [showToast]);

  const importBackup = useCallback(
    async (file, mode = 'merge') => {
      const incoming = await parseTemplatesBackupFile(file);
      if (mode === 'replace') {
        await templateStorage.replaceAll(incoming.families, incoming.versions);
        setFamilies(incoming.families);
        setVersions(incoming.versions);
        setSelectedFamilyId(incoming.families[0]?.familyId || '');
        showToast?.(
          `Đã thay thế toàn bộ mẫu bằng ${incoming.families.length} hãng từ ${file.name}.`,
        );
        return;
      }

      const merged = mergeBackupData(
        familiesRef.current,
        versionsRef.current,
        incoming,
      );
      await templateStorage.saveAll(merged.families, merged.versions);
      setFamilies(merged.families);
      setVersions(merged.versions);
      showToast?.(
        `Đã hợp nhất: thêm ${merged.addedFamilies} hãng và ${merged.addedVersions} phiên bản mới.`,
      );
    },
    [showToast],
  );

  return {
    isReady,
    storageMode,
    families,
    versions,
    selectedFamilyId,
    setSelectedFamilyId,
    selectedFamily,
    syncConfig,
    syncBusy,
    syncMessage,
    updateSyncConfig,
    getFamilyById,
    getVersionById,
    getVersionsForFamily,
    matchFamilyByForwarder,
    getSchemaForTrip,
    createFamily,
    createFamilyWithVersion,
    duplicateFamily,
    removeFamily,
    removeVersion,
    saveNewVersion,
    parseExcelTemplate,
    restoreVersion,
    applyDraftPreview,
    setBlankPreviewVersion,
    testConnection,
    syncNow,
    exportBackup,
    importBackup,
  };
}
