import {useEffect, useState} from 'react';
import {Modal} from '../common/Modal';

function parseMargin(val) {
  const n = Number(val);
  if (!Number.isFinite(n)) return 0;
  return Math.max(0, Math.min(3, Math.round(n * 100) / 100));
}

export function PageSetupModal({
  open,
  config,
  onClose,
  onSave,
  onReset,
}) {
  const [form, setForm] = useState(config);

  useEffect(() => {
    if (open) setForm(config);
  }, [open, config]);

  const updateMargin = (field, raw) => {
    setForm((prev) => ({
      ...prev,
      [field]: raw === '' ? '' : parseMargin(raw),
    }));
  };

  const handleSave = () => {
    const ok = onSave({
      ...form,
      top: parseMargin(form.top),
      bottom: parseMargin(form.bottom),
      left: parseMargin(form.left),
      right: parseMargin(form.right),
      header: parseMargin(form.header),
      footer: parseMargin(form.footer),
    });
    if (ok) onClose();
  };

  const handleReset = () => {
    const ok = onReset();
    if (ok) onClose();
  };

  const isLandscape = form.orientation === 'landscape';
  const previewMargin = {
    top: `${Math.min(26, parseMargin(form.top) * 14)}px`,
    bottom: `${Math.min(26, parseMargin(form.bottom) * 14)}px`,
    left: `${Math.min(26, parseMargin(form.left) * 14)}px`,
    right: `${Math.min(26, parseMargin(form.right) * 14)}px`,
  };

  return (
    <Modal
      id="pageSetupModal"
      open={open}
      title="Cài đặt trang in & Căn lề (Web + Excel)"
      boxClassName="page-setup-modal"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Đóng
          </button>
          <button type="button" className="btn" onClick={handleReset}>
            Khôi phục mặc định
          </button>
          <button
            type="button"
            className="btn btn-primary"
            onClick={handleSave}
          >
            Lưu cài đặt trang
          </button>
        </>
      }
    >
      <p className="page-setup-desc">
        Thiết lập giống mục <strong>Page Setup → Margins</strong> của Excel và
        tự động áp dụng cho cả <strong>in trực tiếp trên web</strong> lẫn{' '}
        <strong>xuất file Excel</strong>. Đơn vị lề: inch (1 in = 2.54 cm).
      </p>

      <div className="page-setup-row">
        <div className="page-setup-orientation">
          <span className="page-setup-label">Hướng giấy:</span>
          <label className="page-setup-radio">
            <input
              type="radio"
              name="pageOrientation"
              checked={form.orientation === 'portrait'}
              onChange={() =>
                setForm((prev) => ({...prev, orientation: 'portrait'}))
              }
            />
            <span>Khổ dọc (Portrait)</span>
          </label>
          <label className="page-setup-radio">
            <input
              type="radio"
              name="pageOrientation"
              checked={form.orientation === 'landscape'}
              onChange={() =>
                setForm((prev) => ({...prev, orientation: 'landscape'}))
              }
            />
            <span>Khổ ngang (Landscape)</span>
          </label>
        </div>

        <label className="page-setup-check">
          <input
            type="checkbox"
            checked={Boolean(form.fitToOnePage)}
            onChange={(e) =>
              setForm((prev) => ({...prev, fitToOnePage: e.target.checked}))
            }
          />
          <span>Vừa gọn 1 trang A4</span>
        </label>
      </div>

      <div className="page-setup-grid">
        <div className="page-setup-slot slot-top">
          <label htmlFor="psTop">Top:</label>
          <input
            id="psTop"
            type="number"
            min="0"
            max="3"
            step="0.05"
            value={form.top}
            onChange={(e) => updateMargin('top', e.target.value)}
          />
        </div>

        <div className="page-setup-slot slot-header">
          <label htmlFor="psHeader">Header:</label>
          <input
            id="psHeader"
            type="number"
            min="0"
            max="3"
            step="0.05"
            value={form.header}
            onChange={(e) => updateMargin('header', e.target.value)}
          />
        </div>

        <div className="page-setup-slot slot-left">
          <label htmlFor="psLeft">Left:</label>
          <input
            id="psLeft"
            type="number"
            min="0"
            max="3"
            step="0.05"
            value={form.left}
            onChange={(e) => updateMargin('left', e.target.value)}
          />
        </div>

        <div className="page-setup-preview-wrap slot-preview" aria-hidden="true">
          <div
            className={`page-setup-paper${isLandscape ? ' is-landscape' : ''}`}
            style={{
              paddingTop: previewMargin.top,
              paddingBottom: previewMargin.bottom,
              paddingLeft: previewMargin.left,
              paddingRight: previewMargin.right,
              alignItems: form.centerHorizontally ? 'center' : 'flex-start',
              justifyContent: form.centerVertically ? 'center' : 'flex-start',
            }}
          >
            <div className="page-setup-mini-table">
              <span />
              <span />
              <span />
              <span />
              <span />
              <span />
            </div>
          </div>
        </div>

        <div className="page-setup-slot slot-right">
          <label htmlFor="psRight">Right:</label>
          <input
            id="psRight"
            type="number"
            min="0"
            max="3"
            step="0.05"
            value={form.right}
            onChange={(e) => updateMargin('right', e.target.value)}
          />
        </div>

        <div className="page-setup-slot slot-bottom">
          <label htmlFor="psBottom">Bottom:</label>
          <input
            id="psBottom"
            type="number"
            min="0"
            max="3"
            step="0.05"
            value={form.bottom}
            onChange={(e) => updateMargin('bottom', e.target.value)}
          />
        </div>

        <div className="page-setup-slot slot-footer">
          <label htmlFor="psFooter">Footer:</label>
          <input
            id="psFooter"
            type="number"
            min="0"
            max="3"
            step="0.05"
            value={form.footer}
            onChange={(e) => updateMargin('footer', e.target.value)}
          />
        </div>
      </div>

      <fieldset className="page-setup-center">
        <legend>Center on page (Căn giữa trang)</legend>
        <label className="page-setup-check">
          <input
            type="checkbox"
            checked={Boolean(form.centerHorizontally)}
            onChange={(e) =>
              setForm((prev) => ({
                ...prev,
                centerHorizontally: e.target.checked,
              }))
            }
          />
          <span>Horizontally (Theo chiều ngang)</span>
        </label>
        <label className="page-setup-check">
          <input
            type="checkbox"
            checked={Boolean(form.centerVertically)}
            onChange={(e) =>
              setForm((prev) => ({
                ...prev,
                centerVertically: e.target.checked,
              }))
            }
          />
          <span>Vertically (Theo chiều dọc)</span>
        </label>
      </fieldset>
    </Modal>
  );
}
