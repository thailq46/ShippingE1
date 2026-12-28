import {useEffect, useMemo, useRef, useState} from 'react';
import {
  ArrowDown,
  ArrowUp,
  CheckCircle2,
  Cloud,
  Copy,
  Download,
  Equal,
  Eye,
  EyeOff,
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
import {Modal} from '../common/Modal';
import {
  DATA_FIELD_OPTIONS,
  cloneConfig,
  nextColumnId,
} from '../../data/mockTemplateManager';

export function TemplateModal({open, manager, onClose, onPreviewApplied}) {
  const {
    groups,
    selectedGroup,
    selectedGroupId,
    setSelectedGroupId,
    syncConfig,
    syncBusy,
    addNewGroup,
    duplicateGroup,
    saveNewVersion,
    restoreVersion,
    applyDraftPreview,
    updateSyncConfig,
    mockTestConnection,
    mockSyncNow,
    exportConfigJson,
    importConfigJson,
  } = manager;

  const [activeTab, setActiveTab] = useState('editor'); // editor | history | sync
  const [searchTerm, setSearchTerm] = useState('');
  const [draft, setDraft] = useState(null);
  const [changeNote, setChangeNote] = useState('');
  const [author, setAuthor] = useState('Lê Quang Thái');
  const [uploadNotice, setUploadNotice] = useState(null); // {fileName}
  const [isDragOver, setIsDragOver] = useState(false);
  const [showApiKey, setShowApiKey] = useState(false);
  const excelInputRef = useRef(null);
  const jsonInputRef = useRef(null);

  const activeVersionObj = useMemo(() => {
    if (!selectedGroup) return null;
    return (
      selectedGroup.versions.find(
        (v) => v.version === selectedGroup.activeVersion,
      ) || selectedGroup.versions[0]
    );
  }, [selectedGroup]);

  useEffect(() => {
    if (!open || !activeVersionObj) return;
    setDraft(cloneConfig(activeVersionObj.config));
    setUploadNotice(null);
    setChangeNote('');
  }, [open, selectedGroupId, activeVersionObj]);

  const filteredGroups = useMemo(() => {
    const kw = searchTerm.trim().toLowerCase();
    if (!kw) return groups;
    return groups.filter(
      (g) =>
        g.name.toLowerCase().includes(kw) ||
        g.templateFile.toLowerCase().includes(kw),
    );
  }, [groups, searchTerm]);

  const totalWidth = useMemo(() => {
    if (!draft?.columns) return 0;
    const sum = draft.columns.reduce(
      (acc, col) => acc + (Number(col.width) || 0),
      0,
    );
    return Math.round(sum * 10) / 10;
  }, [draft]);

  const nextVersionNumber = useMemo(() => {
    if (!selectedGroup) return 1;
    return (
      selectedGroup.versions.reduce((max, v) => Math.max(max, v.version), 0) + 1
    );
  }, [selectedGroup]);

  const updateField = (key, value) => {
    setDraft((prev) => (prev ? {...prev, [key]: value} : prev));
  };

  const updateColumn = (colId, patch) => {
    setDraft((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        columns: prev.columns.map((c) =>
          c.id === colId ? {...c, ...patch} : c,
        ),
      };
    });
  };

  const moveColumn = (index, direction) => {
    setDraft((prev) => {
      if (!prev) return prev;
      const target = index + direction;
      if (target < 0 || target >= prev.columns.length) return prev;
      const next = [...prev.columns];
      const [item] = next.splice(index, 1);
      next.splice(target, 0, item);
      return {...prev, columns: next};
    });
  };

  const removeColumn = (colId) => {
    setDraft((prev) => {
      if (!prev || prev.columns.length <= 1) return prev;
      return {
        ...prev,
        columns: prev.columns.filter((c) => c.id !== colId),
      };
    });
  };

  const addColumn = () => {
    setDraft((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        columns: [
          ...prev.columns,
          {id: nextColumnId(), key: 'custom', label: 'Cột mới', width: 10},
        ],
      };
    });
  };

  const distributeWidthsEvenly = () => {
    setDraft((prev) => {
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

  const handleSimulatedExcelFile = (fileList) => {
    const file = fileList?.[0];
    if (!file) return;
    setUploadNotice({fileName: file.name});
  };

  const handleSaveVersion = () => {
    if (!selectedGroup || !draft) return;
    const source = uploadNotice ? 'Upload Excel' : 'Sửa tay';
    saveNewVersion(selectedGroup.id, draft, changeNote, author, source);
    setChangeNote('');
    setUploadNotice(null);
    setActiveTab('history');
  };

  const handleApplyPreview = () => {
    if (!selectedGroup || !draft) return;
    applyDraftPreview(selectedGroup.formType, draft);
    onPreviewApplied?.(selectedGroup.formType);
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
              onClick={() => {
                addNewGroup();
                setActiveTab('editor');
              }}
            >
              <Plus size={15} />
              Thêm mẫu mới
            </button>
          </div>

          <div className="tm-group-list">
            {filteredGroups.map((group) => {
              const isActive = group.id === selectedGroup?.id;
              const verObj =
                group.versions.find((v) => v.version === group.activeVersion) ||
                group.versions[0];
              const colCount = verObj?.config?.columns?.length || 0;

              return (
                <div
                  key={group.id}
                  role="button"
                  tabIndex={0}
                  className={`tm-group-card${isActive ? ' active' : ''}`}
                  onClick={() => setSelectedGroupId(group.id)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      setSelectedGroupId(group.id);
                    }
                  }}
                >
                  <div className="tm-group-top">
                    <span className="tm-group-name" title={group.name}>
                      {group.name}
                    </span>
                    <span className="tm-ver-badge">v{group.activeVersion}</span>
                  </div>

                  <div className="tm-group-meta">
                    <span>{colCount} cột</span>
                    <span
                      className={`tm-sync-chip ${group.syncStatus === 'synced' ? 'synced' : 'pending'}`}
                    >
                      {group.syncStatus === 'synced'
                        ? 'Đã đồng bộ'
                        : 'Chờ đồng bộ'}
                    </span>
                  </div>

                  <div className="tm-group-actions">
                    <button
                      type="button"
                      className="tm-mini-action"
                      onClick={(e) => {
                        e.stopPropagation();
                        duplicateGroup(group.id);
                        setActiveTab('editor');
                      }}
                    >
                      <Copy size={11} />
                      Nhân bản
                    </button>
                  </div>
                </div>
              );
            })}
            {filteredGroups.length === 0 && (
              <div className="ev-empty" style={{marginTop: 8}}>
                Không tìm thấy mẫu khớp &quot;{searchTerm}&quot;.
              </div>
            )}
          </div>
        </aside>

        {/* ================= RIGHT WORKSPACE ================= */}
        <div className="tm-main">
          {selectedGroup && (
            <>
              <div className="tm-main-header">
                <div className="tm-main-title-row">
                  <div className="tm-main-title">
                    <h4>{selectedGroup.name}</h4>
                    <span className="tm-ver-badge">
                      v{selectedGroup.activeVersion} · Đang dùng
                    </span>
                    <span
                      className={`tm-sync-chip ${selectedGroup.syncStatus === 'synced' ? 'synced' : 'pending'}`}
                    >
                      {selectedGroup.syncStatus === 'synced'
                        ? 'Đã đồng bộ'
                        : 'Chờ đồng bộ'}
                    </span>
                  </div>
                  <span className="tm-main-sub">
                    {selectedGroup.templateFile} · {selectedGroup.versions.length}{' '}
                    phiên bản (dữ liệu mô phỏng RAM)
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
                    Lịch sử phiên bản ({selectedGroup.versions.length})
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
              {activeTab === 'editor' && draft && (
                <>
                  <div className="tm-scroll-body">
                    {/* Simulated Excel Upload Dropzone */}
                    <input
                      ref={excelInputRef}
                      type="file"
                      accept=".xlsx,.xls,.xlsm"
                      hidden
                      onChange={(e) => {
                        handleSimulatedExcelFile(e.target.files);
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
                        handleSimulatedExcelFile(e.dataTransfer.files);
                      }}
                    >
                      <div className="tm-upload-left">
                        <div className="tm-upload-icon">
                          <Upload size={18} />
                        </div>
                        <div className="tm-upload-text">
                          <strong>Upload file Excel mẫu (.xlsx / .xls / .xlsm)</strong>
                          <span>
                            Kéo thả hoặc bấm để chọn file — Pha 1 chỉ mô phỏng
                            giao diện, chưa parse nội dung Excel.
                          </span>
                        </div>
                      </div>
                      <span className="btn btn-sm">Chọn file mẫu</span>
                    </div>

                    {uploadNotice && (
                      <div className="tm-upload-notice" role="status">
                        <div className="tm-upload-notice-text">
                          <CheckCircle2 size={16} />
                          <span>
                            Đã nhận file <strong>{uploadNotice.fileName}</strong>{' '}
                            (chế độ mô phỏng UI) — Kiểm tra cấu trúc bên dưới rồi
                            bấm Lưu để tạo phiên bản mới.
                          </span>
                        </div>
                        <button
                          type="button"
                          className="tm-mini-action"
                          onClick={() => setUploadNotice(null)}
                        >
                          Ẩn
                        </button>
                      </div>
                    )}

                    {/* Group 1: General Info & Display Options */}
                    <div className="tm-section">
                      <div className="tm-section-head">
                        <div>
                          <h5>Nhóm 1 — Thông tin chung &amp; tùy chọn hiển thị</h5>
                          <p>
                            Điều chỉnh nhãn nhận diện, đơn vị giao hàng và các
                            khối phụ trên biên bản.
                          </p>
                        </div>
                      </div>

                      <div className="tm-form-grid">
                        <div className="tm-field">
                          <label htmlFor="tmDisplayName">Tên hãng hiển thị</label>
                          <input
                            id="tmDisplayName"
                            type="text"
                            value={draft.displayName}
                            onChange={(e) =>
                              updateField('displayName', e.target.value)
                            }
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmKeywords">
                            Từ khóa nhận diện (cách nhau dấu phẩy)
                          </label>
                          <input
                            id="tmKeywords"
                            type="text"
                            placeholder="VD: Nippon, NEVN, Nippon Express"
                            value={draft.matchKeywords}
                            onChange={(e) =>
                              updateField('matchKeywords', e.target.value)
                            }
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmDelivererName">
                            Tên đơn vị giao hàng
                          </label>
                          <input
                            id="tmDelivererName"
                            type="text"
                            value={draft.delivererName}
                            onChange={(e) =>
                              updateField('delivererName', e.target.value)
                            }
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmUnitLabel">Đơn vị tính</label>
                          <select
                            id="tmUnitLabel"
                            value={draft.unitLabel}
                            onChange={(e) =>
                              updateField('unitLabel', e.target.value)
                            }
                          >
                            <option value="Pallet">Pallet</option>
                            <option value="CTNs">CTNs</option>
                          </select>
                        </div>

                        <div className="tm-field span-2">
                          <label htmlFor="tmDelivererAddress">
                            Địa chỉ giao hàng
                          </label>
                          <input
                            id="tmDelivererAddress"
                            type="text"
                            value={draft.delivererAddress}
                            onChange={(e) =>
                              updateField('delivererAddress', e.target.value)
                            }
                          />
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmWarehouseLabel">
                            Nhãn vai trò cột đầu chữ ký
                          </label>
                          <select
                            id="tmWarehouseLabel"
                            value={draft.warehouseLabel}
                            onChange={(e) =>
                              updateField('warehouseLabel', e.target.value)
                            }
                          >
                            <option value="Warehouse">Warehouse</option>
                            <option value="Logistics">Logistics</option>
                          </select>
                        </div>

                        <div className="tm-field">
                          <label htmlFor="tmSigCarrier">
                            Tên hãng ở khung chữ ký
                          </label>
                          <input
                            id="tmSigCarrier"
                            type="text"
                            value={draft.signatureCarrier}
                            onChange={(e) =>
                              updateField('signatureCarrier', e.target.value)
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
                                checked={Boolean(draft.showAttachmentConfirmation)}
                                onChange={(e) =>
                                  updateField(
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
                                checked={Boolean(draft.showWeightColumn)}
                                onChange={(e) =>
                                  updateField(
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
                            value={draft.remarkText}
                            onChange={(e) =>
                              updateField('remarkText', e.target.value)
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
                            value={draft.damageNote}
                            onChange={(e) =>
                              updateField('damageNote', e.target.value)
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
                            Đổi thứ tự, tiêu đề (hỗ trợ Enter xuống dòng), trường
                            map dữ liệu và độ rộng (%).
                          </p>
                        </div>
                        <span
                          className={`tm-width-summary ${Math.abs(totalWidth - 100) < 0.01 ? 'ok' : 'warn'}`}
                        >
                          Tổng độ rộng: {totalWidth}%{' '}
                          {Math.abs(totalWidth - 100) < 0.01
                            ? '(Chuẩn)'
                            : '(Khác 100%)'}
                        </span>
                      </div>

                      <div className="tm-col-toolbar">
                        <span className="tm-main-sub">
                          Hiện có <strong>{draft.columns.length}</strong> cột
                        </span>
                        <div style={{display: 'flex', gap: 8, flexWrap: 'wrap'}}>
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
                            {draft.columns.map((col, idx) => (
                              <tr key={col.id}>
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
                                      disabled={idx === draft.columns.length - 1}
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
                                      updateColumn(col.id, {
                                        label: e.target.value,
                                      })
                                    }
                                  />
                                </td>
                                <td>
                                  <select
                                    className="tm-col-select"
                                    value={col.key}
                                    onChange={(e) =>
                                      updateColumn(col.id, {key: e.target.value})
                                    }
                                  >
                                    {DATA_FIELD_OPTIONS.map((opt) => (
                                      <option key={opt.value} value={opt.value}>
                                        {opt.label}
                                      </option>
                                    ))}
                                  </select>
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
                                      updateColumn(col.id, {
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
                                    disabled={draft.columns.length <= 1}
                                    onClick={() => removeColumn(col.id)}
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

                  {/* Sticky Editor Footer */}
                  <div className="tm-sticky-footer">
                    <div className="tm-footer-inputs">
                      <input
                        type="text"
                        className="tm-note-input"
                        placeholder="VD: Thêm cột BOX theo mẫu mới tháng 12..."
                        value={changeNote}
                        onChange={(e) => setChangeNote(e.target.value)}
                      />
                      <input
                        type="text"
                        className="tm-author-input"
                        placeholder="Người sửa"
                        value={author}
                        onChange={(e) => setAuthor(e.target.value)}
                      />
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
                        onClick={handleSaveVersion}
                      >
                        <Save size={14} />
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
                    {selectedGroup.versions.map((ver) => {
                      const isActive =
                        ver.version === selectedGroup.activeVersion;
                      const colNames = (ver.config.columns || [])
                        .map((c) => String(c.label || c.key).replace(/\n/g, ' '))
                        .join(', ');

                      return (
                        <div
                          key={ver.version}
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
                                {ver.source}
                              </span>
                            </div>

                            {!isActive && (
                              <button
                                type="button"
                                className="btn btn-sm btn-soft"
                                onClick={() =>
                                  restoreVersion(selectedGroup.id, ver.version)
                                }
                              >
                                <RotateCcw size={13} />
                                Dùng lại bản này
                              </button>
                            )}
                          </div>

                          <p className="tm-version-note">{ver.note}</p>

                          <div className="tm-version-meta">
                            <span>Thời gian: {ver.createdAt}</span>
                            <span>Người tạo: {ver.author}</span>
                            <span>
                              Số cột: {ver.config.columns?.length || 0} cột
                            </span>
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
                          Chế độ mô phỏng UI — ở Pha 2 sẽ nối trực tiếp Web App
                          URL để đồng bộ cấu hình giữa nhiều máy.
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
                            placeholder="Nhập khóa bí mật nếu có..."
                            value={syncConfig.apiKey}
                            onChange={(e) =>
                              updateSyncConfig({apiKey: e.target.value})
                            }
                          />
                          <button
                            type="button"
                            className="tm-eye-btn"
                            aria-label={showApiKey ? 'Ẩn API Key' : 'Hiện API Key'}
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
                        onClick={mockTestConnection}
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
                        onClick={mockSyncNow}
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
                        {syncConfig.lastSyncAt} · {syncConfig.lastSyncMessage}
                      </span>
                    </div>
                  </div>

                  <div className="tm-section">
                    <div className="tm-section-head">
                      <div>
                        <h5>Sao lưu ngoại tuyến (Offline Backup)</h5>
                        <p>
                          Lưu hoặc khôi phục toàn bộ mẫu biên bản dưới dạng file
                          JSON ngay trên máy.
                        </p>
                      </div>
                    </div>

                    <div className="tm-backup-grid">
                      <div className="tm-backup-card">
                        <div>
                          <strong>Xuất cấu hình (.json)</strong>
                          <p>
                            Tải xuống toàn bộ {groups.length} nhóm mẫu và lịch sử
                            phiên bản hiện có trên RAM.
                          </p>
                        </div>
                        <button
                          type="button"
                          className="btn btn-sm"
                          onClick={exportConfigJson}
                        >
                          <Download size={14} />
                          Xuất cấu hình (.json)
                        </button>
                      </div>

                      <div className="tm-backup-card">
                        <div>
                          <strong>Nhập cấu hình (.json)</strong>
                          <p>
                            Nạp lại danh sách mẫu từ file sao lưu JSON vào bộ
                            nhớ tạm để xem thử ngay.
                          </p>
                        </div>
                        <input
                          ref={jsonInputRef}
                          type="file"
                          accept=".json,application/json"
                          hidden
                          onChange={(e) => {
                            const f = e.target.files?.[0];
                            if (f) importConfigJson(f);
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
