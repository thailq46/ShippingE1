import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  CheckCircle2,
  Cloud,
  Copy,
  Database,
  Download,
  Equal,
  Eye,
  EyeOff,
  FileSpreadsheet,
  History,
  Loader2,
  Plus,
  RefreshCw,
  RotateCcw,
  Save,
  Search,
  SlidersHorizontal,
  Trash2,
  Upload,
} from 'lucide-react';
import {useEffect, useMemo, useRef, useState} from 'react';
import {
  DATA_FIELD_OPTIONS,
  cloneSchema,
  rebuildQuantityCells,
} from '../../data/defaultTemplates';
import {useConfirm} from '../common/ConfirmDialog';
import {Modal} from '../common/Modal';
import {Select} from '../common/Select';

function formatDateTime(iso) {
  if (!iso) return 'Chưa có';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return String(iso);
  return d.toLocaleString('vi-VN');
}

function sourceTypeLabel(sourceType) {
  if (sourceType === 'uploaded_xlsx') return 'Upload Excel';
  if (sourceType === 'manual_edit') return 'Sửa tay';
  return 'Mặc định';
}

function syncStatusMeta(status) {
  if (status === 'synced') return {className: 'synced', label: 'Đã đồng bộ'};
  if (status === 'pending') return {className: 'pending', label: 'Chờ đồng bộ'};
  return {className: 'local', label: 'Lưu cục bộ'};
}

export function TemplateModal({open, manager, onClose, onPreviewApplied}) {
  const confirm = useConfirm();
  const {
    storageMode,
    families,
    selectedFamily,
    selectedFamilyId,
    setSelectedFamilyId,
    getVersionsForFamily,
    syncConfig,
    syncBusy,
    syncMessage,
    updateSyncConfig,
    createFamily,
    duplicateFamily,
    removeFamily,
    saveNewVersion,
    parseExcelTemplate,
    restoreVersion,
    applyDraftPreview,
    testConnection,
    syncNow,
    exportBackup,
    importBackup,
  } = manager;

  const [activeTab, setActiveTab] = useState('editor');
  const [searchTerm, setSearchTerm] = useState('');
  const [draftName, setDraftName] = useState('');
  const [draftKeywords, setDraftKeywords] = useState('');
  const [draftSchema, setDraftSchema] = useState(null);
  const [draftRawFile, setDraftRawFile] = useState(null);
  const [draftSourceType, setDraftSourceType] = useState('manual_edit');
  const [parserWarnings, setParserWarnings] = useState([]);
  const [parserStatus, setParserStatus] = useState(null); // {type, message}
  const [isParsingExcel, setIsParsingExcel] = useState(false);
  const [validationError, setValidationError] = useState('');
  const [changeNote, setChangeNote] = useState('');
  const [author, setAuthor] = useState(
    syncConfig.defaultAuthor || 'Lê Quang Thái',
  );
  const [isDragOver, setIsDragOver] = useState(false);
  const [showApiKey, setShowApiKey] = useState(false);
  const [importMode, setImportMode] = useState('merge'); // 'merge' | 'replace'
  const [isSaving, setIsSaving] = useState(false);
  const excelInputRef = useRef(null);
  const jsonInputRef = useRef(null);

  const familyVersions = useMemo(
    () => (selectedFamily ? getVersionsForFamily(selectedFamily.familyId) : []),
    [getVersionsForFamily, selectedFamily],
  );

  const activeVersionObj = useMemo(() => {
    if (!selectedFamily) return null;
    return (
      familyVersions.find(
        (v) => v.versionId === selectedFamily.activeVersionId,
      ) ||
      familyVersions[0] ||
      null
    );
  }, [familyVersions, selectedFamily]);

  useEffect(() => {
    if (!open || !selectedFamily || !activeVersionObj) return;
    setDraftName(selectedFamily.name);
    setDraftKeywords((selectedFamily.matchKeywords || []).join(', '));
    setDraftSchema(cloneSchema(activeVersionObj.schema));
    setDraftRawFile(null);
    setDraftSourceType('manual_edit');
    setParserWarnings([]);
    setParserStatus(null);
    setValidationError('');
    setChangeNote('');
    setAuthor(syncConfig.defaultAuthor || 'Lê Quang Thái');
  }, [open, selectedFamilyId, activeVersionObj?.versionId]); // eslint-disable-line react-hooks/exhaustive-deps

  const filteredFamilies = useMemo(() => {
    const kw = searchTerm.trim().toLowerCase();
    if (!kw) return families;
    return families.filter(
      (f) =>
        f.name.toLowerCase().includes(kw) ||
        f.familyId.toLowerCase().includes(kw) ||
        (f.matchKeywords || []).some((k) => k.toLowerCase().includes(kw)),
    );
  }, [families, searchTerm]);

  const totalWidth = useMemo(() => {
    if (!draftSchema?.columns) return 0;
    const sum = draftSchema.columns.reduce(
      (acc, col) => acc + (Number(col.width) || 0),
      0,
    );
    return Math.round(sum * 10) / 10;
  }, [draftSchema]);

  const nextVersionNumber = useMemo(() => {
    if (!selectedFamily) return 1;
    const maxFromList = familyVersions.reduce(
      (max, v) => Math.max(max, Number(v.version) || 0),
      Number(selectedFamily.latestVersion) || 0,
    );
    return maxFromList + 1;
  }, [familyVersions, selectedFamily]);

  const updateSchemaField = (key, value) => {
    setDraftSchema((prev) => {
      if (!prev) return prev;
      const next = {...prev, [key]: value};
      if (key === 'showWeightColumn') {
        next.quantityCells = rebuildQuantityCells(next.columns, Boolean(value));
      }
      if (key === 'unitLabel') {
        next.metricLabel = value;
      }
      if (key === 'warehouseLabel') {
        const roles = Array.isArray(next.signatureRoles)
          ? [...next.signatureRoles]
          : [
              value,
              'Security',
              'Driver (Lái xe)',
              'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)',
            ];
        roles[0] = value;
        next.signatureRoles = roles;
      }
      return next;
    });
  };

  const updateColumn = (index, patch) => {
    setDraftSchema((prev) => {
      if (!prev) return prev;
      const nextColumns = prev.columns.map((c, idx) =>
        idx === index ? {...c, ...patch} : c,
      );
      return {
        ...prev,
        columns: nextColumns,
        quantityCells: rebuildQuantityCells(
          nextColumns,
          Boolean(prev.showWeightColumn),
        ),
      };
    });
  };

  const moveColumn = (index, direction) => {
    setDraftSchema((prev) => {
      if (!prev) return prev;
      const target = index + direction;
      if (target < 0 || target >= prev.columns.length) return prev;
      const next = [...prev.columns];
      const [item] = next.splice(index, 1);
      next.splice(target, 0, item);
      return {...prev, columns: next};
    });
  };

  const removeColumn = (index) => {
    setDraftSchema((prev) => {
      if (!prev || prev.columns.length <= 1) return prev;
      const nextColumns = prev.columns.filter((_, idx) => idx !== index);
      return {
        ...prev,
        columns: nextColumns,
        quantityCells: rebuildQuantityCells(
          nextColumns,
          Boolean(prev.showWeightColumn),
        ),
      };
    });
  };

  const addColumn = () => {
    setDraftSchema((prev) => {
      if (!prev) return prev;
      const nextColumns = [
        ...prev.columns,
        {key: 'custom', label: 'Cột mới', width: 10},
      ];
      return {
        ...prev,
        columns: nextColumns,
        quantityCells: rebuildQuantityCells(
          nextColumns,
          Boolean(prev.showWeightColumn),
        ),
      };
    });
  };

  const distributeWidthsEvenly = () => {
    setDraftSchema((prev) => {
      if (!prev || prev.columns.length === 0) return prev;
      const n = prev.columns.length;
      const base = Math.floor(100 / n);
      const remainder = 100 - base * n;
      return {
        ...prev,
        columns: prev.columns.map((col, idx) => ({
          ...col,
          width: base + (idx === n - 1 ? remainder : 0),
        })),
      };
    });
  };

  const handleExcelFilePicked = async (fileList) => {
    const file = fileList?.[0];
    if (!file || isParsingExcel) return;
    if (!/\.(xls|xlsx|xlsm)$/i.test(file.name)) {
      setParserStatus({
        type: 'error',
        message: 'Chỉ hỗ trợ file Excel .xls, .xlsx hoặc .xlsm.',
      });
      return;
    }

    setIsParsingExcel(true);
    setParserStatus(null);
    setParserWarnings([]);

    try {
      const parsed = await parseExcelTemplate(file);
      setDraftSchema(parsed.draftSchema);
      setDraftRawFile(parsed.rawFile);
      setDraftSourceType('uploaded_xlsx');
      setParserWarnings(parsed.warnings || []);
      if (!changeNote.trim()) {
        setChangeNote(`Cập nhật cấu trúc từ file ${file.name}`);
      }
      setParserStatus({
        type: 'success',
        message: `Đã trích xuất ${parsed.draftSchema.columns.length} cột từ "${file.name}" (Sheet: ${parsed.sheetName}, dòng tiêu đề: ${parsed.headerRowNumber}). Kiểm tra lại trước khi bấm Lưu.`,
      });
    } catch (error) {
      setParserStatus({
        type: 'error',
        message:
          error instanceof Error
            ? error.message
            : 'Không đọc được file Excel mẫu.',
      });
    } finally {
      setIsParsingExcel(false);
    }
  };

  const handleSaveVersion = async () => {
    if (!selectedFamily || !draftSchema || isSaving) return;
    setValidationError('');
    setIsSaving(true);
    try {
      const res = await saveNewVersion({
        familyId: selectedFamily.familyId,
        name: draftName,
        matchKeywords: draftKeywords,
        schema: {
          ...draftSchema,
          displayForwarder: draftName || draftSchema.displayForwarder,
        },
        changeNote,
        createdBy: author,
        sourceType: draftSourceType,
        rawFile: draftRawFile,
      });
      if (!res.ok) {
        setValidationError(res.error || 'Dữ liệu chưa hợp lệ.');
        return;
      }
      setChangeNote('');
      setDraftRawFile(null);
      setDraftSourceType('manual_edit');
      setParserWarnings([]);
      setParserStatus(null);
      setActiveTab('history');
    } finally {
      setIsSaving(false);
    }
  };

  const handleApplyPreview = () => {
    if (!selectedFamily || !draftSchema) return;
    applyDraftPreview(selectedFamily.familyId, {
      ...draftSchema,
      displayForwarder: draftName || draftSchema.displayForwarder,
    });
    onPreviewApplied?.(selectedFamily.familyId);
  };

  const handleImportJson = async (file) => {
    if (!file) return;
    if (importMode === 'replace') {
      const ok = await confirm({
        title: 'Thay thế toàn bộ mẫu biên bản?',
        message:
          'Thay thế toàn bộ mẫu biên bản hiện tại bằng dữ liệu từ file JSON?',
        variant: 'warning',
        confirmText: 'Thay thế',
        cancelText: 'Hủy',
      });
      if (!ok) return;
    }
    try {
      await importBackup(file, importMode);
    } catch (error) {
      setParserStatus({
        type: 'error',
        message:
          error instanceof Error ? error.message : 'Không nhập được file JSON.',
      });
    }
  };

  return (
    <Modal
      id="templateModal"
      open={open}
      title="Quản lý mẫu biên bản"
      boxClassName="tm-modal-box"
      onClose={onClose}
    >
      <div className="tm-shell">
        {/* ================= LEFT SIDEBAR ================= */}
        <aside className="tm-sidebar" aria-label="Danh sách hãng mẫu biên bản">
          <div className="tm-sidebar-top">
            <div className="tm-storage-pill" title="Bộ lưu trữ cục bộ hiện tại">
              <Database size={12} />
              <span>Lưu trữ: {storageMode}</span>
            </div>

            <div className="tm-search-wrap">
              <Search size={14} />
              <input
                type="text"
                className="tm-search-input"
                placeholder="Tìm nhanh mẫu..."
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
              />
            </div>

            <button
              type="button"
              className="btn btn-sm btn-primary"
              style={{width: '100%'}}
              onClick={async () => {
                await createFamily();
                setActiveTab('editor');
              }}
            >
              <Plus size={15} />
              Thêm mẫu mới
            </button>
          </div>

          <div className="tm-group-list">
            {filteredFamilies.map((family) => {
              const isActive = family.familyId === selectedFamily?.familyId;
              const famVers = getVersionsForFamily(family.familyId);
              const verObj =
                famVers.find((v) => v.versionId === family.activeVersionId) ||
                famVers[0];
              const colCount = verObj?.schema?.columns?.length || 0;
              const syncMeta = syncStatusMeta(family.syncStatus);

              return (
                <div
                  key={family.familyId}
                  role="button"
                  tabIndex={0}
                  className={`tm-group-card${isActive ? ' active' : ''}`}
                  onClick={() => setSelectedFamilyId(family.familyId)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      setSelectedFamilyId(family.familyId);
                    }
                  }}
                >
                  <div className="tm-group-top">
                    <span className="tm-group-name" title={family.name}>
                      {family.name}
                    </span>
                    <span className="tm-ver-badge">
                      v{verObj?.version || family.latestVersion || 1}
                    </span>
                  </div>

                  <div className="tm-group-meta">
                    <span>{colCount} cột</span>
                    <span className={`tm-sync-chip ${syncMeta.className}`}>
                      {syncMeta.label}
                    </span>
                  </div>

                  <div className="tm-group-actions">
                    <button
                      type="button"
                      className="tm-mini-action"
                      onClick={async (e) => {
                        e.stopPropagation();
                        await duplicateFamily(family.familyId);
                        setActiveTab('editor');
                      }}
                    >
                      <Copy size={11} />
                      Nhân bản
                    </button>
                    {families.length > 1 && (
                      <button
                        type="button"
                        className="tm-mini-action danger"
                        title={`Xóa mẫu ${family.name}`}
                        onClick={async (e) => {
                          e.stopPropagation();
                          const ok = await confirm({
                            title: 'Xóa mẫu biên bản',
                            message: `Xóa mẫu "${family.name}" và toàn bộ lịch sử phiên bản cục bộ của mẫu này?`,
                            variant: 'danger',
                            confirmText: 'Xóa mẫu',
                            cancelText: 'Hủy',
                          });
                          if (ok) {
                            await removeFamily(family.familyId);
                          }
                        }}
                      >
                        <Trash2 size={11} />
                        Xóa
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
            {filteredFamilies.length === 0 && (
              <div className="ev-empty" style={{marginTop: 8}}>
                Không tìm thấy mẫu khớp &quot;{searchTerm}&quot;.
              </div>
            )}
          </div>
        </aside>

        {/* ================= RIGHT WORKSPACE ================= */}
        <div className="tm-main">
          {selectedFamily && (
            <>
              <div className="tm-main-header">
                <div className="tm-main-title-row">
                  <div className="tm-main-title">
                    <h4>{selectedFamily.name}</h4>
                    <span className="tm-ver-badge">
                      v{activeVersionObj?.version || 1} · Đang dùng
                    </span>
                    <span
                      className={`tm-sync-chip ${syncStatusMeta(selectedFamily.syncStatus).className}`}
                    >
                      {syncStatusMeta(selectedFamily.syncStatus).label}
                    </span>
                  </div>
                  <span className="tm-main-sub">
                    Mã: {selectedFamily.familyId} · {familyVersions.length}{' '}
                    phiên bản
                  </span>
                </div>

                <div className="tm-tabs" role="tablist">
                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeTab === 'editor'}
                    className={`tm-tab${activeTab === 'editor' ? ' active' : ''}`}
                    onClick={() => setActiveTab('editor')}
                  >
                    <SlidersHorizontal size={15} />
                    Cấu hình biên bản
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeTab === 'history'}
                    className={`tm-tab${activeTab === 'history' ? ' active' : ''}`}
                    onClick={() => setActiveTab('history')}
                  >
                    <History size={15} />
                    Lịch sử phiên bản ({familyVersions.length})
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeTab === 'sync'}
                    className={`tm-tab${activeTab === 'sync' ? ' active' : ''}`}
                    onClick={() => setActiveTab('sync')}
                  >
                    <Cloud size={15} />
                    Đồng bộ Google Sheets &amp; Sao lưu
                  </button>
                </div>
              </div>

              {/* ---------- TAB 1: EDITOR ---------- */}
              {activeTab === 'editor' && draftSchema && (
                <>
                  <div className="tm-scroll-body">
                    <input
                      ref={excelInputRef}
                      type="file"
                      accept=".xlsx,.xls,.xlsm"
                      hidden
                      onChange={(e) => {
                        handleExcelFilePicked(e.target.files);
                        e.target.value = '';
                      }}
                    />
                    <div
                      className={`tm-upload-box${isDragOver ? ' dragover' : ''}`}
                      role="button"
                      tabIndex={0}
                      onClick={() => excelInputRef.current?.click()}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          e.preventDefault();
                          excelInputRef.current?.click();
                        }
                      }}
                      onDragOver={(e) => {
                        e.preventDefault();
                        setIsDragOver(true);
                      }}
                      onDragLeave={() => setIsDragOver(false)}
                      onDrop={(e) => {
                        e.preventDefault();
                        setIsDragOver(false);
                        handleExcelFilePicked(e.dataTransfer.files);
                      }}
                    >
                      <div className="tm-upload-left">
                        <div className="tm-upload-icon">
                          {isParsingExcel ? (
                            <Loader2 size={18} className="tm-spin" />
                          ) : (
                            <Upload size={18} />
                          )}
                        </div>
                        <div className="tm-upload-text">
                          <strong>
                            Upload file Excel mẫu (.xlsx / .xls / .xlsm)
                          </strong>
                          <span>
                            Tự động đọc dòng tiêu đề, độ rộng cột, ô gộp và các
                            khối cố định để tạo draftSchema.
                          </span>
                        </div>
                      </div>
                      <span className="btn btn-sm">
                        {isParsingExcel ? 'Đang đọc...' : 'Chọn file mẫu'}
                      </span>
                    </div>

                    {parserStatus && (
                      <div
                        className={`tm-upload-notice${parserStatus.type === 'error' ? ' is-error' : ''}`}
                        role="status"
                      >
                        <div className="tm-upload-notice-text">
                          {parserStatus.type === 'error' ? (
                            <AlertTriangle size={16} />
                          ) : (
                            <CheckCircle2 size={16} />
                          )}
                          <span>{parserStatus.message}</span>
                        </div>
                        <button
                          type="button"
                          className="tm-mini-action"
                          onClick={() => setParserStatus(null)}
                        >
                          Ẩn
                        </button>
                      </div>
                    )}

                    {draftRawFile && (
                      <div className="tm-rawfile-chip">
                        <FileSpreadsheet size={15} />
                        <span>
                          Đang đính kèm file gốc:{' '}
                          <strong>{draftRawFile.fileName}</strong>
                        </span>
                        <button
                          type="button"
                          className="tm-mini-action"
                          onClick={() => {
                            setDraftRawFile(null);
                            setDraftSourceType('manual_edit');
                          }}
                        >
                          Gỡ file
                        </button>
                      </div>
                    )}

                    {parserWarnings.length > 0 && (
                      <div className="tm-warning-box" role="alert">
                        <strong>
                          <AlertTriangle size={14} /> Cần kiểm tra lại map cột (
                          {parserWarnings.length} cảnh báo):
                        </strong>
                        <ul>
                          {parserWarnings.map((w, idx) => (
                            <li key={idx}>{w}</li>
                          ))}
                        </ul>
                      </div>
                    )}

                    {/* Group 1: General Info */}
                    <div className="tm-section">
                      <div className="tm-section-head">
                        <div>
                          <h5>
                            Nhóm 1 — Thông tin chung &amp; tùy chọn hiển thị
                          </h5>
                          <p>
                            Điều chỉnh tên nhận diện, từ khóa khớp hãng và các
                            khối cố định trên biên bản.
                          </p>
                        </div>
                      </div>

                      <div className="tm-form-grid">
                        <div className="tm-field">
                          <label htmlFor="tmDisplayName">
                            Tên hãng hiển thị *
                          </label>
                          <input
                            id="tmDisplayName"
                            type="text"
                            value={draftName}
                            onChange={(e) => setDraftName(e.target.value)}
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmKeywords">
                            Từ khóa nhận diện (cách nhau dấu phẩy)
                          </label>
                          <input
                            id="tmKeywords"
                            type="text"
                            placeholder="VD: nippon, nippon express"
                            value={draftKeywords}
                            onChange={(e) => setDraftKeywords(e.target.value)}
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmDelivererName">
                            Tên đơn vị giao hàng
                          </label>
                          <input
                            id="tmDelivererName"
                            type="text"
                            value={draftSchema.delivererName || ''}
                            onChange={(e) =>
                              updateSchemaField('delivererName', e.target.value)
                            }
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmUnitLabel">Đơn vị tính</label>
                          <Select
                            id="tmUnitLabel"
                            value={draftSchema.unitLabel || 'Pallet'}
                            options={[
                              {value: 'Pallet', label: 'Pallet'},
                              {value: 'CTNs', label: 'CTNs'},
                            ]}
                            onChange={(val) =>
                              updateSchemaField('unitLabel', val)
                            }
                            menuMinWidth={180}
                          />
                        </div>

                        <div className="tm-field span-2">
                          <label htmlFor="tmDelivererAddress">
                            Địa chỉ giao hàng
                          </label>
                          <input
                            id="tmDelivererAddress"
                            type="text"
                            value={draftSchema.delivererAddress || ''}
                            onChange={(e) =>
                              updateSchemaField(
                                'delivererAddress',
                                e.target.value,
                              )
                            }
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmWarehouseLabel">
                            Nhãn vai trò cột đầu chữ ký
                          </label>
                          <Select
                            id="tmWarehouseLabel"
                            value={draftSchema.warehouseLabel || 'Warehouse'}
                            options={[
                              {value: 'Warehouse', label: 'Warehouse'},
                              {value: 'Logistics', label: 'Logistics'},
                            ]}
                            onChange={(val) =>
                              updateSchemaField('warehouseLabel', val)
                            }
                            menuMinWidth={180}
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmSigCarrier">
                            Tên hãng ở khung chữ ký
                          </label>
                          <input
                            id="tmSigCarrier"
                            type="text"
                            value={draftSchema.signatureCarrier || ''}
                            onChange={(e) =>
                              updateSchemaField(
                                'signatureCarrier',
                                e.target.value,
                              )
                            }
                          />
                        </div>

                        <div className="tm-field span-2">
                          <div className="tm-switch-row">
                            <label className="tm-switch-card">
                              <span>
                                Hiện khung &quot;Xác nhận chứng từ kèm theo
                                (Yes/No)&quot;
                              </span>
                              <input
                                type="checkbox"
                                checked={Boolean(
                                  draftSchema.showAttachmentConfirmation,
                                )}
                                onChange={(e) =>
                                  updateSchemaField(
                                    'showAttachmentConfirmation',
                                    e.target.checked,
                                  )
                                }
                              />
                            </label>
                            <label className="tm-switch-card">
                              <span>Hiện cột trọng lượng KG</span>
                              <input
                                type="checkbox"
                                checked={Boolean(draftSchema.showWeightColumn)}
                                onChange={(e) =>
                                  updateSchemaField(
                                    'showWeightColumn',
                                    e.target.checked,
                                  )
                                }
                              />
                            </label>
                          </div>
                        </div>

                        <div className="tm-field span-2">
                          <label htmlFor="tmRemarkText">
                            Nội dung dòng Ghi chú / Remark
                          </label>
                          <textarea
                            id="tmRemarkText"
                            value={draftSchema.remarkText || ''}
                            onChange={(e) =>
                              updateSchemaField('remarkText', e.target.value)
                            }
                          />
                        </div>

                        <div className="tm-field span-2">
                          <label htmlFor="tmDamageNote">
                            Lưu ý tình trạng kiện (damageNote — có thể để trống)
                          </label>
                          <textarea
                            id="tmDamageNote"
                            placeholder="VD: Kiện hàng không bị móp méo, pallet nhựa không bị sứt mẻ."
                            value={draftSchema.damageNote || ''}
                            onChange={(e) =>
                              updateSchemaField('damageNote', e.target.value)
                            }
                          />
                        </div>
                      </div>
                    </div>

                    {/* Group 2: Columns Builder */}
                    <div className="tm-section">
                      <div className="tm-section-head">
                        <div>
                          <h5>Nhóm 2 — Cấu trúc cột bảng hàng hóa</h5>
                          <p>
                            Đổi thứ tự, tiêu đề (Enter xuống dòng), trường map
                            dữ liệu và độ rộng (%).
                          </p>
                        </div>
                        <span
                          className={`tm-width-summary ${Math.abs(totalWidth - 100) < 0.01 ? 'ok' : 'warn'}`}
                        >
                          Tổng độ rộng: {totalWidth}%{' '}
                          {Math.abs(totalWidth - 100) < 0.01
                            ? '(Chuẩn)'
                            : '(Cảnh báo ≠ 100%)'}
                        </span>
                      </div>

                      <div className="tm-col-toolbar">
                        <span className="tm-main-sub">
                          Hiện có <strong>{draftSchema.columns.length}</strong>{' '}
                          cột
                        </span>
                        <div
                          style={{display: 'flex', gap: 8, flexWrap: 'wrap'}}
                        >
                          <button
                            type="button"
                            className="btn btn-sm"
                            onClick={distributeWidthsEvenly}
                          >
                            <Equal size={14} />
                            Tự chia đều %
                          </button>
                          <button
                            type="button"
                            className="btn btn-sm btn-soft"
                            onClick={addColumn}
                          >
                            <Plus size={14} />
                            Thêm cột
                          </button>
                        </div>
                      </div>

                      <div className="tm-col-table-wrap">
                        <table className="tm-col-table">
                          <thead>
                            <tr>
                              <th style={{width: 68}}>Thứ tự</th>
                              <th>Tiêu đề cột (xuống dòng = \n)</th>
                              <th style={{width: 210}}>Trường dữ liệu map</th>
                              <th style={{width: 96, textAlign: 'right'}}>
                                Độ rộng (%)
                              </th>
                              <th style={{width: 52, textAlign: 'center'}}>
                                Xóa
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            {draftSchema.columns.map((col, idx) => (
                              <tr key={`${col.key}-${idx}`}>
                                <td>
                                  <div className="tm-order-btns">
                                    <button
                                      type="button"
                                      className="tm-order-btn"
                                      title="Đẩy lên"
                                      disabled={idx === 0}
                                      onClick={() => moveColumn(idx, -1)}
                                    >
                                      <ArrowUp size={13} />
                                    </button>
                                    <button
                                      type="button"
                                      className="tm-order-btn"
                                      title="Đẩy xuống"
                                      disabled={
                                        idx === draftSchema.columns.length - 1
                                      }
                                      onClick={() => moveColumn(idx, 1)}
                                    >
                                      <ArrowDown size={13} />
                                    </button>
                                  </div>
                                </td>
                                <td>
                                  <textarea
                                    className="tm-col-textarea"
                                    rows={1}
                                    value={col.label}
                                    onChange={(e) =>
                                      updateColumn(idx, {
                                        label: e.target.value,
                                      })
                                    }
                                  />
                                </td>
                                <td>
                                  <Select
                                    size="compact"
                                    value={col.key}
                                    options={DATA_FIELD_OPTIONS}
                                    searchable
                                    searchPlaceholder="Tìm trường dữ liệu..."
                                    ariaLabel="Trường map dữ liệu"
                                    menuMinWidth={268}
                                    onChange={(val) =>
                                      updateColumn(idx, {key: val})
                                    }
                                  />
                                </td>
                                <td style={{textAlign: 'right'}}>
                                  <input
                                    type="number"
                                    min={1}
                                    max={100}
                                    step={1}
                                    className="tm-col-input tm-col-width-input"
                                    value={col.width}
                                    onChange={(e) =>
                                      updateColumn(idx, {
                                        width: Number(e.target.value) || 0,
                                      })
                                    }
                                  />
                                </td>
                                <td style={{textAlign: 'center'}}>
                                  <button
                                    type="button"
                                    className="tm-order-btn danger"
                                    title="Xóa cột"
                                    disabled={draftSchema.columns.length <= 1}
                                    onClick={() => removeColumn(idx)}
                                  >
                                    <Trash2 size={13} />
                                  </button>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>

                  <div className="tm-sticky-footer">
                    <div className="tm-footer-left">
                      <div className="tm-footer-inputs">
                        <input
                          type="text"
                          className="tm-note-input"
                          placeholder="Ghi chú thay đổi (bắt buộc)..."
                          value={changeNote}
                          onChange={(e) => {
                            setChangeNote(e.target.value);
                            if (validationError) setValidationError('');
                          }}
                        />
                        <input
                          type="text"
                          className="tm-author-input"
                          placeholder="Người sửa"
                          value={author}
                          onChange={(e) => setAuthor(e.target.value)}
                        />
                      </div>
                      {validationError && (
                        <span className="tm-validation-error">
                          {validationError}
                        </span>
                      )}
                    </div>

                    <div className="tm-footer-btns">
                      <button
                        type="button"
                        className="btn btn-sm"
                        onClick={handleApplyPreview}
                      >
                        <Eye size={14} />
                        Áp dụng xem thử
                      </button>
                      <button
                        type="button"
                        className="btn btn-sm btn-primary"
                        disabled={isSaving}
                        onClick={handleSaveVersion}
                      >
                        {isSaving ? (
                          <Loader2 size={14} className="tm-spin" />
                        ) : (
                          <Save size={14} />
                        )}
                        Lưu thành v{nextVersionNumber}
                      </button>
                    </div>
                  </div>
                </>
              )}

              {/* ---------- TAB 2: VERSION HISTORY ---------- */}
              {activeTab === 'history' && (
                <div className="tm-scroll-body">
                  <div className="tm-version-list">
                    {familyVersions.map((ver) => {
                      const isActive =
                        ver.versionId === selectedFamily.activeVersionId;
                      const colNames = (ver.schema?.columns || [])
                        .map((c) =>
                          String(c.label || c.key).replace(/\n/g, ' '),
                        )
                        .join(', ');
                      const vSync = syncStatusMeta(ver.syncStatus);

                      return (
                        <div
                          key={ver.versionId}
                          className={`tm-version-card${isActive ? ' is-active' : ''}`}
                        >
                          <div className="tm-version-top">
                            <div className="tm-version-title">
                              <span className="tm-version-num">
                                v{ver.version}
                              </span>
                              {isActive && (
                                <span className="ev-pill success">
                                  Đang dùng
                                </span>
                              )}
                              <span className="ev-pill neutral">
                                {sourceTypeLabel(ver.sourceType)}
                              </span>
                              <span
                                className={`tm-sync-chip ${vSync.className}`}
                              >
                                {vSync.label}
                              </span>
                            </div>

                            {!isActive && (
                              <button
                                type="button"
                                className="btn btn-sm btn-soft"
                                onClick={() =>
                                  restoreVersion(
                                    selectedFamily.familyId,
                                    ver.versionId,
                                  )
                                }
                              >
                                <RotateCcw size={13} />
                                Dùng lại bản này
                              </button>
                            )}
                          </div>

                          <p className="tm-version-note">{ver.changeNote}</p>

                          <div className="tm-version-meta">
                            <span>
                              Thời gian: {formatDateTime(ver.createdAt)}
                            </span>
                            <span>Người tạo: {ver.createdBy}</span>
                            <span>
                              Số cột: {ver.schema?.columns?.length || 0} cột
                            </span>
                            {ver.rawFileUrl && (
                              <a
                                href={ver.rawFileUrl}
                                target="_blank"
                                rel="noreferrer"
                                className="tm-drive-link"
                              >
                                Mở file gốc (Drive)
                              </a>
                            )}
                          </div>

                          <div className="tm-version-cols">
                            <strong>Danh sách cột:</strong> {colNames}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* ---------- TAB 3: SYNC & BACKUP ---------- */}
              {activeTab === 'sync' && (
                <div className="tm-scroll-body">
                  <div className="tm-section">
                    <div className="tm-section-head">
                      <div>
                        <h5>Kết nối Google Sheets (Apps Script)</h5>
                        <p>
                          Chỉ đồng bộ cấu trúc mẫu (Schema) và tùy chọn file mẫu
                          trống. Tuyệt đối không gửi dữ liệu chuyến, hóa đơn hay
                          chữ ký.
                        </p>
                      </div>
                    </div>

                    <div className="tm-form-grid">
                      <div className="tm-field span-2">
                        <label htmlFor="tmWebAppUrl">Web App URL</label>
                        <input
                          id="tmWebAppUrl"
                          type="url"
                          placeholder="https://script.google.com/macros/s/.../exec"
                          value={syncConfig.webAppUrl}
                          onChange={(e) =>
                            updateSyncConfig({webAppUrl: e.target.value})
                          }
                        />
                      </div>

                      <div className="tm-field span-2">
                        <label htmlFor="tmApiKey">API Key (tùy chọn)</label>
                        <div className="tm-password-wrap">
                          <input
                            id="tmApiKey"
                            type={showApiKey ? 'text' : 'password'}
                            placeholder="Nhập khóa khớp với Script Properties API_KEY..."
                            value={syncConfig.apiKey}
                            onChange={(e) =>
                              updateSyncConfig({apiKey: e.target.value})
                            }
                          />
                          <button
                            type="button"
                            className="tm-eye-btn"
                            aria-label={
                              showApiKey ? 'Ẩn API Key' : 'Hiện API Key'
                            }
                            onClick={() => setShowApiKey((prev) => !prev)}
                          >
                            {showApiKey ? (
                              <EyeOff size={15} />
                            ) : (
                              <Eye size={15} />
                            )}
                          </button>
                        </div>
                      </div>
                    </div>

                    <div className="tm-sync-actions">
                      <button
                        type="button"
                        className="btn btn-sm"
                        disabled={Boolean(syncBusy)}
                        onClick={testConnection}
                      >
                        {syncBusy === 'test' ? (
                          <Loader2 size={14} className="tm-spin" />
                        ) : (
                          <CheckCircle2 size={14} />
                        )}
                        Kiểm tra kết nối
                      </button>

                      <button
                        type="button"
                        className="btn btn-sm btn-primary"
                        disabled={Boolean(syncBusy)}
                        onClick={syncNow}
                      >
                        {syncBusy === 'sync' ? (
                          <Loader2 size={14} className="tm-spin" />
                        ) : (
                          <RefreshCw size={14} />
                        )}
                        Đồng bộ ngay
                      </button>
                    </div>

                    <div className="tm-sync-status-line">
                      <Cloud size={15} />
                      <span>
                        <strong>Đồng bộ gần nhất:</strong>{' '}
                        {formatDateTime(syncConfig.lastSyncedAt)} ·{' '}
                        {syncMessage}
                      </span>
                    </div>
                  </div>

                  <div className="tm-section">
                    <div className="tm-section-head">
                      <div>
                        <h5>Sao lưu ngoại tuyến (Offline Backup)</h5>
                        <p>
                          Tự động lược bỏ dữ liệu nhị phân{' '}
                          <code>rawFile.buffer</code> khi xuất file JSON.
                        </p>
                      </div>
                    </div>

                    <div className="tm-backup-grid">
                      <div className="tm-backup-card">
                        <div>
                          <strong>Xuất cấu hình (.json)</strong>
                          <p>
                            Tải xuống file{' '}
                            <code>bbgh-templates-backup-YYYYMMDD.json</code> gồm{' '}
                            {families.length} hãng và toàn bộ lịch sử phiên bản.
                          </p>
                        </div>
                        <button
                          type="button"
                          className="btn btn-sm"
                          onClick={exportBackup}
                        >
                          <Download size={14} />
                          Xuất cấu hình (.json)
                        </button>
                      </div>

                      <div className="tm-backup-card">
                        <div>
                          <strong>Nhập cấu hình (.json)</strong>
                          <p>
                            Chọn chế độ hợp nhất (giữ nguyên mẫu hiện có) hoặc
                            thay thế toàn bộ.
                          </p>
                          <div className="tm-import-mode-row">
                            <label>
                              <input
                                type="radio"
                                name="tmImportMode"
                                checked={importMode === 'merge'}
                                onChange={() => setImportMode('merge')}
                              />
                              Hợp nhất
                            </label>
                            <label>
                              <input
                                type="radio"
                                name="tmImportMode"
                                checked={importMode === 'replace'}
                                onChange={() => setImportMode('replace')}
                              />
                              Thay thế
                            </label>
                          </div>
                        </div>
                        <input
                          ref={jsonInputRef}
                          type="file"
                          accept=".json,application/json"
                          hidden
                          onChange={(e) => {
                            const f = e.target.files?.[0];
                            if (f) handleImportJson(f);
                            e.target.value = '';
                          }}
                        />
                        <button
                          type="button"
                          className="btn btn-sm btn-soft"
                          onClick={() => jsonInputRef.current?.click()}
                        >
                          <Upload size={14} />
                          Nhập cấu hình (.json)
                        </button>
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </>
          )}
        </div>
      </div>
    </Modal>
  );
}
