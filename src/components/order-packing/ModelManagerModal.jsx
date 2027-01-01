import {
  Archive,
  CheckCircle2,
  FolderKanban,
  Loader2,
  Pencil,
  Plus,
  RotateCcw,
  Save,
  SearchCheck,
} from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import {
  MODEL_COLOR_PRESETS,
  extractSpreadsheetId,
  formatModelBadgeLabel,
  groupModelsByProject,
  validateModelForm,
} from '../../utils/modelRegistryHelpers';
import { useConfirm } from '../common/ConfirmDialog';
import { Modal } from '../common/Modal';

const EMPTY_FORM = {
  project: 'P26',
  modelName: '',
  spreadsheetUrl: '',
  a1SheetName: 'A1',
  planSheetName: 'Plan ship',
  pkSheetName: 'Check sheet PK',
  color: MODEL_COLOR_PRESETS[1],
  status: 'active',
};

export function ModelManagerModal({
  open,
  models = [],
  activeModelKey = '',
  isSaving = false,
  onClose,
  onInspectSpreadsheet,
  onSaveModel,
  onToggleStatus,
  onSelectModel,
  showToast,
}) {
  const confirm = useConfirm();
  const [showArchived, setShowArchived] = useState(false);
  const [editingKey, setEditingKey] = useState(null); // null = list view, 'NEW' = create, or modelKey = edit
  const [form, setForm] = useState(EMPTY_FORM);
  const [errors, setErrors] = useState({});
  const [inspecting, setInspecting] = useState(false);
  const [inspectResult, setInspectResult] = useState(null); // { spreadsheetName, sheetNames }

  useEffect(() => {
    if (!open) return;
    setEditingKey(null);
    setErrors({});
    setInspectResult(null);
  }, [open]);

  const { projects: allProjectNames } = useMemo(
    () => groupModelsByProject(models, { includeArchived: true }),
    [models],
  );

  const visibleGroups = useMemo(
    () => groupModelsByProject(models, { includeArchived: showArchived }),
    [models, showArchived],
  );

  const archivedCount = useMemo(
    () => models.filter((m) => m.status === 'archived').length,
    [models],
  );

  const extractedId = useMemo(
    () => extractSpreadsheetId(form.spreadsheetUrl),
    [form.spreadsheetUrl],
  );

  const openCreateForm = () => {
    const nextColor =
      MODEL_COLOR_PRESETS[models.length % MODEL_COLOR_PRESETS.length];
    setForm({
      ...EMPTY_FORM,
      project: allProjectNames[0] || 'P26',
      color: nextColor,
    });
    setErrors({});
    setInspectResult(null);
    setEditingKey('NEW');
  };

  const openEditForm = (m) => {
    setForm({
      project: m.project,
      modelName: m.modelName,
      spreadsheetUrl: m.spreadsheetId
        ? `https://docs.google.com/spreadsheets/d/${m.spreadsheetId}/edit`
        : '',
      a1SheetName: m.a1SheetName || 'A1',
      planSheetName: m.planSheetName || 'Plan ship',
      pkSheetName: m.pkSheetName || 'Check sheet PK',
      color: m.color || MODEL_COLOR_PRESETS[0],
      status: m.status || 'active',
    });
    setErrors({});
    setInspectResult(null);
    setEditingKey(m.modelKey);
  };

  const handleInspect = async () => {
    const id = extractSpreadsheetId(form.spreadsheetUrl);
    if (!id) {
      setErrors((prev) => ({
        ...prev,
        spreadsheetUrl:
          'Hãy dán đúng link Google Sheets (https://docs.google.com/spreadsheets/d/...).',
      }));
      return;
    }
    setInspecting(true);
    setInspectResult(null);
    try {
      const info = await onInspectSpreadsheet(id);
      setInspectResult(info);
      setForm((prev) => ({
        ...prev,
        a1SheetName: info?.detected?.a1SheetName || prev.a1SheetName,
        planSheetName: info?.detected?.planSheetName || prev.planSheetName,
        pkSheetName: info?.detected?.pkSheetName || prev.pkSheetName,
      }));
      setErrors((prev) => {
        const next = { ...prev };
        delete next.spreadsheetUrl;
        return next;
      });
      showToast?.(`Kết nối thành công: "${info.spreadsheetName}".`);
    } catch (err) {
      showToast?.(err?.message || 'Không kiểm tra được file Google Sheets.');
    } finally {
      setInspecting(false);
    }
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    const isEdit = Boolean(editingKey && editingKey !== 'NEW');
    const checked = validateModelForm(form, models, {
      isEdit,
      originalKey: isEdit ? editingKey : '',
    });
    if (!checked.ok) {
      setErrors(checked.errors);
      const firstErr = Object.values(checked.errors)[0];
      showToast?.(firstErr || 'Vui lòng kiểm tra lại thông tin Model.');
      return;
    }
    setErrors({});
    const res = await onSaveModel({
      mode: isEdit ? 'update' : 'create',
      originalKey: isEdit ? editingKey : '',
      ...checked.value,
    });
    if (res?.ok) {
      setEditingKey(null);
      setInspectResult(null);
      if (!isEdit && res.model) {
        onSelectModel?.(res.model.modelKey, res.model);
      }
    }
  };

  const handleArchiveToggle = async (m) => {
    const nextStatus = m.status === 'archived' ? 'active' : 'archived';
    const label = formatModelBadgeLabel(m);
    const ok = await confirm({
      title:
        nextStatus === 'archived'
          ? `Lưu trữ Model ${label}?`
          : `Khôi phục Model ${label}?`,
      message:
        nextStatus === 'archived'
          ? 'Model này sẽ tạm ẩn khỏi dropdown chọn nhanh. Dữ liệu trên Google Sheets vẫn giữ nguyên.'
          : 'Model sẽ xuất hiện lại trên dropdown chọn nhanh.',
      variant: nextStatus === 'archived' ? 'warning' : 'info',
      confirmText: nextStatus === 'archived' ? 'Lưu trữ' : 'Khôi phục',
      cancelText: 'Hủy',
    });
    if (!ok) return;
    await onToggleStatus(m.modelKey, nextStatus);
  };

  const isEditingForm = Boolean(editingKey);

  return (
    <Modal
      id="op-model-manager-modal"
      open={open}
      title={
        isEditingForm
          ? editingKey === 'NEW'
            ? 'Thêm Dự án / Model mới'
            : 'Chỉnh sửa Model'
          : 'Quản lý Dự án / Model'
      }
      boxClassName="op-model-modal-box"
      onClose={onClose}
      footer={
        isEditingForm ? (
          <>
            <button
              type="button"
              className="btn"
              disabled={isSaving}
              onClick={() => {
                setEditingKey(null);
                setErrors({});
                setInspectResult(null);
              }}
            >
              Quay lại
            </button>
            <button
              type="submit"
              form="op-model-form"
              className="btn btn-primary"
              disabled={isSaving}
            >
              {isSaving ? (
                <Loader2 size={15} className="op-spin" />
              ) : (
                <Save size={15} />
              )}
              {editingKey === 'NEW' ? 'Lưu Model mới' : 'Lưu thay đổi'}
            </button>
          </>
        ) : (
          <>
            {archivedCount > 0 && (
              <label className="op-checkbox-row" style={{ marginRight: 'auto' }}>
                <input
                  type="checkbox"
                  checked={showArchived}
                  onChange={(e) => setShowArchived(e.target.checked)}
                />
                Hiện cả đã lưu trữ ({archivedCount})
              </label>
            )}
            <button type="button" className="btn" onClick={onClose}>
              Đóng
            </button>
            <button
              type="button"
              className="btn btn-primary"
              onClick={openCreateForm}
            >
              <Plus size={15} />
              Thêm Model
            </button>
          </>
        )
      }
    >
      {!isEditingForm ? (
        <div className="op-model-list-wrap">
          <div className="op-model-intro">
            <FolderKanban size={16} />
            <span>
              Mỗi Model trỏ tới <strong>1 file Google Sheets riêng</strong> nhưng dùng chung
              1 Web App URL duy nhất. Chỉ cần dán link Google Sheets để thêm mới.
            </span>
          </div>

          {visibleGroups.projects.map((proj) => (
            <div key={proj} className="op-model-group">
              <div className="op-model-group-title">Dự án {proj}</div>
              <div className="op-model-cards">
                {visibleGroups.byProject[proj].map((m) => {
                  const isActive = m.modelKey === activeModelKey;
                  return (
                    <div
                      key={m.modelKey}
                      className={`op-model-card${isActive ? ' is-current' : ''}${
                        m.status === 'archived' ? ' is-archived' : ''
                      }`}
                    >
                      <div className="op-model-card-head">
                        <span
                          className="op-model-dot"
                          style={{ backgroundColor: m.color || '#6366f1' }}
                        />
                        <strong className="op-model-card-name">
                          {formatModelBadgeLabel(m)}
                        </strong>
                        {isActive && (
                          <span className="op-badge op-badge-full">Đang mở</span>
                        )}
                        {m.status === 'archived' && (
                          <span className="op-badge op-badge-neutral">Đã lưu trữ</span>
                        )}
                      </div>
                      <div className="op-model-card-meta">
                        Sheet: <code>{m.a1SheetName}</code> ·{' '}
                        <code>{m.planSheetName}</code> · <code>{m.pkSheetName}</code>
                      </div>
                      <div className="op-model-card-actions">
                        {!isActive && m.status !== 'archived' && (
                          <button
                            type="button"
                            className="btn btn-sm btn-primary"
                            onClick={() => {
                              onSelectModel?.(m.modelKey, m);
                              onClose?.();
                            }}
                          >
                            Mở
                          </button>
                        )}
                        <button
                          type="button"
                          className="btn btn-sm"
                          onClick={() => openEditForm(m)}
                        >
                          <Pencil size={12} />
                          Sửa
                        </button>
                        {models.length > 1 && !m.isLegacyDefault && (
                          <button
                            type="button"
                            className="btn btn-sm"
                            disabled={isSaving}
                            onClick={() => handleArchiveToggle(m)}
                          >
                            {m.status === 'archived' ? (
                              <>
                                <RotateCcw size={12} />
                                Khôi phục
                              </>
                            ) : (
                              <>
                                <Archive size={12} />
                                Lưu trữ
                              </>
                            )}
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          ))}
        </div>
      ) : (
        <form id="op-model-form" className="op-form" onSubmit={handleSubmit}>
          <div className="op-form-grid">
            <div className="op-form-field">
              <label className="op-form-label" htmlFor="op-model-project">
                Dự án *
              </label>
              <input
                id="op-model-project"
                list="op-project-suggestions"
                type="text"
                className={`op-form-input${errors.project ? ' is-err' : ''}`}
                placeholder="VD: P26, P27"
                value={form.project}
                onChange={(e) => {
                  setForm((f) => ({ ...f, project: e.target.value }));
                  setErrors((er) => ({ ...er, project: '' }));
                }}
              />
              <datalist id="op-project-suggestions">
                {allProjectNames.map((p) => (
                  <option key={p} value={p} />
                ))}
              </datalist>
              {errors.project && <span className="op-field-err">{errors.project}</span>}
            </div>

            <div className="op-form-field">
              <label className="op-form-label" htmlFor="op-model-name">
                Tên Model *
              </label>
              <input
                id="op-model-name"
                type="text"
                className={`op-form-input${errors.modelName ? ' is-err' : ''}`}
                placeholder="VD: 4CS4, PKK4"
                value={form.modelName}
                onChange={(e) => {
                  setForm((f) => ({ ...f, modelName: e.target.value }));
                  setErrors((er) => ({ ...er, modelName: '' }));
                }}
              />
              {errors.modelName && (
                <span className="op-field-err">{errors.modelName}</span>
              )}
            </div>
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-model-url">
              Link Google Sheets *
            </label>
            <div className="op-model-url-row">
              <input
                id="op-model-url"
                type="text"
                className={`op-form-input${errors.spreadsheetUrl ? ' is-err' : ''}`}
                placeholder="Dán link: https://docs.google.com/spreadsheets/d/..."
                value={form.spreadsheetUrl}
                onChange={(e) => {
                  setForm((f) => ({ ...f, spreadsheetUrl: e.target.value }));
                  setErrors((er) => ({ ...er, spreadsheetUrl: '' }));
                  setInspectResult(null);
                }}
              />
              <button
                type="button"
                className="btn btn-sm"
                style={{ flexShrink: 0, height: 36 }}
                disabled={inspecting || !form.spreadsheetUrl.trim()}
                onClick={handleInspect}
              >
                {inspecting ? (
                  <Loader2 size={14} className="op-spin" />
                ) : (
                  <SearchCheck size={14} />
                )}
                Kiểm tra &amp; Tự điền
              </button>
            </div>
            {extractedId && (
              <span className="op-form-hint">
                ID tự tách: <code>{extractedId}</code>
              </span>
            )}
            {errors.spreadsheetUrl && (
              <span className="op-field-err">{errors.spreadsheetUrl}</span>
            )}
            {inspectResult && (
              <div className="op-model-inspect-ok">
                <CheckCircle2 size={14} />
                <span>
                  Đã mở <strong>{inspectResult.spreadsheetName}</strong> · Các tab:{' '}
                  {(inspectResult.sheetNames || []).join(', ')}
                </span>
              </div>
            )}
          </div>

          <div className="op-form-grid op-model-sheets-grid">
            <div className="op-form-field">
              <label className="op-form-label">Tab Master A1</label>
              <input
                type="text"
                className="op-form-input"
                list="op-sheet-suggestions"
                value={form.a1SheetName}
                onChange={(e) =>
                  setForm((f) => ({ ...f, a1SheetName: e.target.value }))
                }
              />
            </div>
            <div className="op-form-field">
              <label className="op-form-label">Tab Plan ship</label>
              <input
                type="text"
                className="op-form-input"
                list="op-sheet-suggestions"
                value={form.planSheetName}
                onChange={(e) =>
                  setForm((f) => ({ ...f, planSheetName: e.target.value }))
                }
              />
            </div>
            <div className="op-form-field">
              <label className="op-form-label">Tab Check sheet PK</label>
              <input
                type="text"
                className="op-form-input"
                list="op-sheet-suggestions"
                value={form.pkSheetName}
                onChange={(e) =>
                  setForm((f) => ({ ...f, pkSheetName: e.target.value }))
                }
              />
            </div>
            <datalist id="op-sheet-suggestions">
              {(inspectResult?.sheetNames || []).map((name) => (
                <option key={name} value={name} />
              ))}
            </datalist>
          </div>

          <div className="op-form-field">
            <label className="op-form-label">Màu nhãn nhận diện</label>
            <div className="op-model-color-row">
              {MODEL_COLOR_PRESETS.map((hex) => (
                <button
                  key={hex}
                  type="button"
                  aria-label={`Chọn màu ${hex}`}
                  className={`op-model-color-swatch${form.color === hex ? ' is-selected' : ''}`}
                  style={{ backgroundColor: hex }}
                  onClick={() => setForm((f) => ({ ...f, color: hex }))}
                />
              ))}
            </div>
          </div>
        </form>
      )}
    </Modal>
  );
}
