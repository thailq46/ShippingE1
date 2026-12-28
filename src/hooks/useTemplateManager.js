import {useCallback, useMemo, useState} from 'react';
import {
  cloneConfig,
  configToLayoutOverride,
  createInitialTemplateGroups,
  formatNowTimestamp,
  nextColumnId,
} from '../data/mockTemplateManager';

export function useTemplateManager(showToast) {
  const [groups, setGroups] = useState(createInitialTemplateGroups);
  const [selectedGroupId, setSelectedGroupId] = useState('dgf');
  const [previewVersionByFormType, setPreviewVersionByFormType] = useState({});
  const [draftPreviewByFormType, setDraftPreviewByFormType] = useState({});
  const [syncConfig, setSyncConfig] = useState({
    webAppUrl: '',
    apiKey: '',
    lastSyncAt: 'Chưa đồng bộ trong phiên này',
    lastSyncMessage: 'Chế độ mô phỏng UI — dữ liệu đang lưu trên RAM.',
  });
  const [syncBusy, setSyncBusy] = useState(null); // 'test' | 'sync' | null

  const selectedGroup = useMemo(
    () => groups.find((g) => g.id === selectedGroupId) || groups[0] || null,
    [groups, selectedGroupId],
  );

  const addNewGroup = useCallback(() => {
    const newId = `custom-${Date.now()}`;
    const newName = `Hãng mới ${groups.length + 1}`;
    const now = formatNowTimestamp();
    const newGroup = {
      id: newId,
      formType: 'nippon',
      name: newName,
      templateFile: `${newName}.xlsx`,
      syncStatus: 'pending',
      activeVersion: 1,
      versions: [
        {
          version: 1,
          source: 'Sửa tay',
          createdAt: now,
          author: 'Người dùng',
          note: 'Tạo mẫu mới (mô phỏng UI)',
          config: {
            displayName: newName,
            templateFile: `${newName}.xlsx`,
            matchKeywords: newName,
            delivererName: 'Fushan Technology ( Viet Nam) LLC',
            delivererAddress:
              'Road 6 No.8, VSIP Bac Ninh Industrial, Phu Chan Commune, Tu Son Town, Bac Ninh City, Viet Nam',
            unitLabel: 'Pallet',
            warehouseLabel: 'Warehouse',
            signatureCarrier: newName,
            showAttachmentConfirmation: true,
            showWeightColumn: true,
            remarkText:
              'Ghi chú/ Remark: Hàng nguyên đai, nguyên kiện (Cargo was deliveried under seal & intact packages)',
            damageNote: '',
            columns: [
              {id: nextColumnId(), key: 'no', label: 'No.', width: 8},
              {id: nextColumnId(), key: 'dnn', label: 'DNN', width: 16},
              {id: nextColumnId(), key: 'plts', label: 'PLTS', width: 10},
              {id: nextColumnId(), key: 'inv', label: 'Invoice', width: 16},
              {
                id: nextColumnId(),
                key: 'ticket',
                label: 'MOVEMENT\nTICKET',
                width: 16,
              },
              {id: nextColumnId(), key: 'pn', label: 'PN', width: 22},
              {id: nextColumnId(), key: 'qty', label: 'Qty\npcs', width: 12},
            ],
          },
        },
      ],
    };
    setGroups((prev) => [newGroup, ...prev]);
    setSelectedGroupId(newId);
    showToast?.(`Đã tạo mẫu mới "${newName}" (trên RAM).`);
  }, [groups.length, showToast]);

  const duplicateGroup = useCallback(
    (groupId) => {
      const target = groups.find((g) => g.id === groupId);
      if (!target) return;
      const activeVer =
        target.versions.find((v) => v.version === target.activeVersion) ||
        target.versions[0];
      const copyId = `${target.id}-copy-${Date.now()}`;
      const copyName = `${target.name} (Bản sao)`;
      const copiedConfig = cloneConfig(activeVer.config);
      copiedConfig.displayName = copyName;

      const copyGroup = {
        id: copyId,
        formType: target.formType,
        name: copyName,
        templateFile: target.templateFile,
        syncStatus: 'pending',
        activeVersion: 1,
        versions: [
          {
            version: 1,
            source: 'Sửa tay',
            createdAt: formatNowTimestamp(),
            author: 'Người dùng',
            note: `Nhân bản từ ${target.name} v${activeVer.version}`,
            config: copiedConfig,
          },
        ],
      };

      setGroups((prev) => {
        const idx = prev.findIndex((g) => g.id === groupId);
        const next = [...prev];
        next.splice(idx + 1, 0, copyGroup);
        return next;
      });
      setSelectedGroupId(copyId);
      showToast?.(`Đã nhân bản "${target.name}" thành "${copyName}".`);
    },
    [groups, showToast],
  );

  const saveNewVersion = useCallback(
    (groupId, draftConfig, note, author, source = 'Sửa tay') => {
      let nextVersionNum = 1;
      let formType = 'nippon';
      setGroups((prev) =>
        prev.map((g) => {
          if (g.id !== groupId) return g;
          formType = g.formType;
          const maxV = g.versions.reduce(
            (max, v) => Math.max(max, v.version),
            0,
          );
          nextVersionNum = maxV + 1;
          const savedConfig = cloneConfig(draftConfig);
          const newEntry = {
            version: nextVersionNum,
            source,
            createdAt: formatNowTimestamp(),
            author: String(author || '').trim() || 'Người dùng',
            note:
              String(note || '').trim() ||
              `Cập nhật cấu hình v${nextVersionNum}`,
            config: savedConfig,
          };
          return {
            ...g,
            name: savedConfig.displayName || g.name,
            syncStatus: 'pending',
            activeVersion: nextVersionNum,
            versions: [newEntry, ...g.versions],
          };
        }),
      );
      setDraftPreviewByFormType((prev) => {
        const next = {...prev};
        delete next[formType];
        return next;
      });
      setPreviewVersionByFormType((prev) => ({
        ...prev,
        [formType]: nextVersionNum,
      }));
      showToast?.(`Đã lưu phiên bản v${nextVersionNum} (trên RAM).`);
      return nextVersionNum;
    },
    [showToast],
  );

  const restoreVersion = useCallback(
    (groupId, versionNumber) => {
      const target = groups.find((g) => g.id === groupId);
      if (!target) return;
      const found = target.versions.find((v) => v.version === versionNumber);
      if (!found) return;

      setGroups((prev) =>
        prev.map((g) =>
          g.id === groupId
            ? {
                ...g,
                name: found.config.displayName || g.name,
                activeVersion: versionNumber,
                syncStatus: 'pending',
              }
            : g,
        ),
      );
      setDraftPreviewByFormType((prev) => {
        const next = {...prev};
        delete next[target.formType];
        return next;
      });
      setPreviewVersionByFormType((prev) => ({
        ...prev,
        [target.formType]: versionNumber,
      }));
      showToast?.(
        `Đã chuyển "${target.name}" sang dùng lại phiên bản v${versionNumber}.`,
      );
    },
    [groups, showToast],
  );

  const applyDraftPreview = useCallback(
    (formType, draftConfig) => {
      setDraftPreviewByFormType((prev) => ({
        ...prev,
        [formType]: cloneConfig(draftConfig),
      }));
      showToast?.(
        'Đã áp dụng cấu hình xem thử lên khung biên bản ngoài màn hình chính.',
      );
    },
    [showToast],
  );

  const clearDraftPreview = useCallback((formType) => {
    setDraftPreviewByFormType((prev) => {
      if (!prev[formType]) return prev;
      const next = {...prev};
      delete next[formType];
      return next;
    });
  }, []);

  const setPreviewVersion = useCallback((formType, versionNumber) => {
    setDraftPreviewByFormType((prev) => {
      if (!prev[formType]) return prev;
      const next = {...prev};
      delete next[formType];
      return next;
    });
    setPreviewVersionByFormType((prev) => ({
      ...prev,
      [formType]: Number(versionNumber),
    }));
  }, []);

  const getGroupForFormType = useCallback(
    (formType) =>
      groups.find((g) => g.formType === formType && !g.id.includes('-copy-')) ||
      groups.find((g) => g.formType === formType) ||
      groups[0] ||
      null,
    [groups],
  );

  const getPreviewContext = useCallback(
    (formType) => {
      const group = getGroupForFormType(formType);
      if (!group) {
        return {
          group: null,
          versions: [],
          selectedVersion: null,
          activeVersion: null,
          isDraftPreview: false,
          layoutOverride: null,
        };
      }
      const draftConfig = draftPreviewByFormType[formType];
      const requestedVer =
        previewVersionByFormType[formType] ?? group.activeVersion;
      const versionObj =
        group.versions.find((v) => v.version === requestedVer) ||
        group.versions.find((v) => v.version === group.activeVersion) ||
        group.versions[0];

      const effectiveConfig = draftConfig || versionObj?.config || null;
      return {
        group,
        versions: group.versions,
        selectedVersion: versionObj?.version ?? group.activeVersion,
        activeVersion: group.activeVersion,
        isDraftPreview: Boolean(draftConfig),
        layoutOverride: effectiveConfig
          ? configToLayoutOverride(effectiveConfig, group.formType)
          : null,
      };
    },
    [draftPreviewByFormType, getGroupForFormType, previewVersionByFormType],
  );

  const updateSyncConfig = useCallback((patch) => {
    setSyncConfig((prev) => ({...prev, ...patch}));
  }, []);

  const mockTestConnection = useCallback(() => {
    if (syncBusy) return;
    setSyncBusy('test');
    window.setTimeout(() => {
      setSyncBusy(null);
      const url = syncConfig.webAppUrl.trim();
      const message = url
        ? `Mô phỏng: Đã kiểm tra kết nối tới ${url.slice(0, 48)}... (OK 200).`
        : 'Mô phỏng: Chưa nhập Web App URL, sử dụng kết nối giả lập thành công.';
      setSyncConfig((prev) => ({
        ...prev,
        lastSyncMessage: message,
      }));
      showToast?.('Kiểm tra kết nối thành công (mô phỏng UI).');
    }, 500);
  }, [showToast, syncBusy, syncConfig.webAppUrl]);

  const mockSyncNow = useCallback(() => {
    if (syncBusy) return;
    setSyncBusy('sync');
    window.setTimeout(() => {
      const now = formatNowTimestamp();
      setGroups((prev) => prev.map((g) => ({...g, syncStatus: 'synced'})));
      setSyncConfig((prev) => ({
        ...prev,
        lastSyncAt: now,
        lastSyncMessage: `Đã đồng bộ mô phỏng ${groups.length} nhóm mẫu lúc ${now}.`,
      }));
      setSyncBusy(null);
      showToast?.(`Đã đồng bộ ${groups.length} nhóm mẫu (mô phỏng UI).`);
    }, 500);
  }, [groups.length, showToast, syncBusy]);

  const exportConfigJson = useCallback(() => {
    const payload = {
      exportedAt: new Date().toISOString(),
      app: 'DeliveryHub Template Manager (Phase 1 UI Prototype)',
      groups,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: 'application/json;charset=utf-8',
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'delivery-templates-backup.json';
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast?.('Đã xuất file cấu hình delivery-templates-backup.json.');
  }, [groups, showToast]);

  const importConfigJson = useCallback(
    async (file) => {
      if (!file) return;
      try {
        const text = await file.text();
        const parsed = JSON.parse(text);
        if (!Array.isArray(parsed?.groups) || parsed.groups.length === 0) {
          throw new Error('File JSON không có danh sách "groups" hợp lệ.');
        }
        setGroups(parsed.groups);
        setSelectedGroupId(parsed.groups[0].id);
        showToast?.(
          `Đã nhập ${parsed.groups.length} nhóm mẫu từ ${file.name} (trên RAM).`,
        );
      } catch (error) {
        showToast?.(
          error instanceof Error
            ? `Lỗi nhập JSON: ${error.message}`
            : 'Không thể đọc file JSON.',
        );
      }
    },
    [showToast],
  );

  return {
    groups,
    selectedGroupId,
    setSelectedGroupId,
    selectedGroup,
    syncConfig,
    syncBusy,
    addNewGroup,
    duplicateGroup,
    saveNewVersion,
    restoreVersion,
    applyDraftPreview,
    clearDraftPreview,
    setPreviewVersion,
    getPreviewContext,
    updateSyncConfig,
    mockTestConnection,
    mockSyncNow,
    exportConfigJson,
    importConfigJson,
  };
}
