import {PenTool, Type} from 'lucide-react';
import {useEffect, useRef, useState} from 'react';
import {Modal} from '../common/Modal';

const SCRIPT_FONT_FAMILY =
  '"Palatino Linotype", "Book Antiqua", "Times New Roman", serif';

function renderScriptSignatureDataUrl(text) {
  const lines = String(text || '')
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((line) => line.trimEnd());
  while (lines.length > 0 && !lines[0].trim()) lines.shift();
  while (lines.length > 0 && !lines[lines.length - 1].trim()) lines.pop();
  if (lines.length === 0) return '';

  const width = 560;
  const height = 180;
  const dpr = Math.min(window.devicePixelRatio || 2, 2);
  const canvas = document.createElement('canvas');
  canvas.width = width * dpr;
  canvas.height = height * dpr;
  const ctx = canvas.getContext('2d');
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, width, height);

  const lineHeightFactor = 1.22;
  const maxWidth = width - 40;
  const maxHeight = height - 24;
  let fontSize = lines.length === 1 ? 62 : 48;
  ctx.fillStyle = '#111827';
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'left';

  while (fontSize > 18) {
    ctx.font = `italic 600 ${fontSize}px ${SCRIPT_FONT_FAMILY}`;
    const widest = Math.max(
      ...lines.map((line) => ctx.measureText(line || ' ').width),
    );
    const totalHeight = lines.length * fontSize * lineHeightFactor;
    if (widest <= maxWidth && totalHeight <= maxHeight) break;
    fontSize -= 2;
  }

  const lineStep = fontSize * lineHeightFactor;
  const startY = height / 2 - ((lines.length - 1) * lineStep) / 2;
  lines.forEach((line, idx) => {
    ctx.fillText(line, 20, startY + idx * lineStep);
  });
  return canvas.toDataURL('image/png');
}

export function SignatureModal({
  open,
  mode = 'trip',
  initialSignature,
  hasDefaultSignature = false,
  onClose,
  onSave,
  onClearSaved,
  onError,
}) {
  const isDefaultMode = mode === 'default';
  const canvasRef = useRef(null);
  const [canvasEl, setCanvasEl] = useState(null);
  const drawingRef = useRef(false);
  const hasInkRef = useRef(false);
  const [tab, setTab] = useState('draw');
  const [typedText, setTypedText] = useState('');
  const [textStyle, setTextStyle] = useState('script');
  const [applyAsDefault, setApplyAsDefault] = useState(isDefaultMode);

  const applyCanvasStrokeStyle = (ctx) => {
    ctx.strokeStyle = '#111827';
    ctx.lineWidth = 2.4;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
  };

  const syncCanvasBackingStore = (canvas, {preserveBitmap = false} = {}) => {
    if (!canvas) return null;
    const width = canvas.clientWidth || canvas.getBoundingClientRect().width;
    const height = canvas.clientHeight || canvas.getBoundingClientRect().height;
    if (width <= 0 || height <= 0) return null;
    const dpr = window.devicePixelRatio || 1;
    const targetW = Math.round(width * dpr);
    const targetH = Math.round(height * dpr);

    if (canvas.width === targetW && canvas.height === targetH) {
      const ctx = canvas.getContext('2d');
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      applyCanvasStrokeStyle(ctx);
      return {ctx, width, height, dpr};
    }

    let snapshot = null;
    if (preserveBitmap && hasInkRef.current && canvas.width > 0 && canvas.height > 0) {
      snapshot = canvas.toDataURL('image/png');
    }

    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, width, height);
    applyCanvasStrokeStyle(ctx);

    if (snapshot) {
      const img = new Image();
      img.onload = () => {
        ctx.drawImage(img, 0, 0, width, height);
      };
      img.src = snapshot;
    }
    return {ctx, width, height, dpr};
  };

  useEffect(() => {
    if (!open) return;
    if (initialSignature?.mode === 'text') {
      setTab('text');
      setTypedText(initialSignature.text || '');
      setTextStyle(initialSignature.textStyle || 'plain');
    } else if (
      initialSignature?.mode === 'draw' &&
      initialSignature.textStyle === 'script' &&
      initialSignature.sourceText
    ) {
      setTab('text');
      setTypedText(initialSignature.sourceText);
      setTextStyle('script');
    } else {
      setTab('draw');
      setTypedText('');
      setTextStyle('script');
    }
    setApplyAsDefault(isDefaultMode);
  }, [open, initialSignature, isDefaultMode]);

  useEffect(() => {
    if (!open || tab !== 'draw' || !canvasEl) return undefined;
    const drawInitial =
      initialSignature?.mode === 'draw' &&
      initialSignature.textStyle !== 'script'
        ? initialSignature.dataUrl
        : '';
    hasInkRef.current = Boolean(drawInitial);

    let cancelled = false;
    const setup = () => {
      if (cancelled || !canvasEl) return;
      const metrics = syncCanvasBackingStore(canvasEl, {preserveBitmap: false});
      if (!metrics) return;
      const {ctx, width, height} = metrics;
      ctx.clearRect(0, 0, width, height);
      if (drawInitial) {
        const img = new Image();
        img.onload = () => {
          if (!cancelled) ctx.drawImage(img, 0, 0, width, height);
        };
        img.src = drawInitial;
      }
    };

    setup();
    const frame = requestAnimationFrame(setup);

    let observer = null;
    if (typeof ResizeObserver !== 'undefined') {
      observer = new ResizeObserver(() => {
        if (!cancelled) syncCanvasBackingStore(canvasEl, {preserveBitmap: true});
      });
      observer.observe(canvasEl);
    }

    return () => {
      cancelled = true;
      cancelAnimationFrame(frame);
      observer?.disconnect();
    };
  }, [open, tab, initialSignature, canvasEl]);

  const getPos = (e) => {
    const canvas = canvasRef.current;
    const bounds = canvas.getBoundingClientRect();
    const logicalWidth = canvas.clientWidth || bounds.width || 1;
    const logicalHeight = canvas.clientHeight || bounds.height || 1;
    return {
      x: ((e.clientX - bounds.left) / (bounds.width || 1)) * logicalWidth,
      y: ((e.clientY - bounds.top) / (bounds.height || 1)) * logicalHeight,
    };
  };

  const handlePointerDown = (e) => {
    if (e.button !== 0 && e.pointerType === 'mouse') return;
    const canvas = canvasRef.current;
    if (!canvas) return;
    // Guarantee backing store & stroke style match actual rendered CSS size before first ink
    syncCanvasBackingStore(canvas, {preserveBitmap: true});
    const ctx = canvas.getContext('2d');
    const {x, y} = getPos(e);
    drawingRef.current = true;
    hasInkRef.current = true;
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + 0.01, y + 0.01);
    ctx.stroke();
    canvas.setPointerCapture(e.pointerId);
    e.preventDefault();
  };

  const handlePointerMove = (e) => {
    if (!drawingRef.current) return;
    const canvas = canvasRef.current;
    const ctx = canvas.getContext('2d');
    const {x, y} = getPos(e);
    ctx.lineTo(x, y);
    ctx.stroke();
    e.preventDefault();
  };

  const handlePointerUp = (e) => {
    drawingRef.current = false;
    const canvas = canvasRef.current;
    if (canvas?.hasPointerCapture?.(e.pointerId)) {
      canvas.releasePointerCapture(e.pointerId);
    }
  };

  const handleClear = () => {
    if (tab === 'text') {
      setTypedText('');
      return;
    }
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.restore();
    hasInkRef.current = false;
  };

  const handleRemoveSaved = () => {
    onClearSaved?.(isDefaultMode ? applyAsDefault : false);
    onClose();
  };

  const handleSave = () => {
    if (tab === 'text') {
      const cleaned = typedText.trim();
      if (!cleaned) {
        onError?.('Vui lòng nhập tên hoặc chữ ký trước khi lưu.');
        return;
      }
      if (textStyle === 'script') {
        const dataUrl = renderScriptSignatureDataUrl(cleaned);
        onSave(
          {mode: 'draw', dataUrl, sourceText: cleaned, textStyle: 'script'},
          applyAsDefault,
        );
      } else {
        onSave({mode: 'text', text: cleaned, textStyle}, applyAsDefault);
      }
      onClose();
      return;
    }

    if (!hasInkRef.current) {
      onError?.('Vui lòng ký trước khi lưu.');
      return;
    }
    onSave(
      {mode: 'draw', dataUrl: canvasRef.current.toDataURL('image/png')},
      applyAsDefault,
    );
    onClose();
  };

  const canClearSaved = isDefaultMode
    ? hasDefaultSignature
    : Boolean(initialSignature);

  return (
    <Modal
      id="signatureModal"
      open={open}
      title={isDefaultMode ? 'Cập nhật chữ ký mặc định' : 'Ký xác nhận của kho'}
      boxClassName="signature-modal"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={handleClear}>
            {tab === 'text' ? 'Xóa nội dung' : 'Xóa chữ ký'}
          </button>
          {canClearSaved && (
            <button type="button" className="btn" onClick={handleRemoveSaved}>
              {isDefaultMode ? 'Gỡ mặc định' : 'Bỏ chữ ký ô này'}
            </button>
          )}
          <button type="button" className="btn" onClick={onClose}>
            Hủy
          </button>
          <button
            type="button"
            className="btn btn-primary"
            onClick={handleSave}
          >
            {isDefaultMode ? 'Lưu làm mặc định' : 'Lưu chữ ký'}
          </button>
        </>
      }
    >
      <div
        className="signature-tabs"
        role="tablist"
        aria-label="Cách ký xác nhận"
      >
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'draw'}
          className={`signature-tab${tab === 'draw' ? ' is-active' : ''}`}
          onClick={() => setTab('draw')}
        >
          <PenTool size={15} aria-hidden="true" />
          <span>Vẽ chữ ký</span>
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'text'}
          className={`signature-tab${tab === 'text' ? ' is-active' : ''}`}
          onClick={() => setTab('text')}
        >
          <Type size={15} aria-hidden="true" />
          <span>Nhập tay</span>
        </button>
      </div>

      {tab === 'draw' ? (
        <>
          <p className="signature-hint">
            Dùng chuột hoặc màn hình cảm ứng để ký vào khung bên dưới.
          </p>
          <canvas
            ref={(el) => {
              canvasRef.current = el;
              setCanvasEl(el);
            }}
            className="signature-canvas"
            aria-label="Khung ký tên"
            onPointerDown={handlePointerDown}
            onPointerMove={handlePointerMove}
            onPointerUp={handlePointerUp}
            onPointerCancel={handlePointerUp}
            onPointerLeave={handlePointerUp}
          />
        </>
      ) : (
        <div className="signature-text-panel">
          <p className="signature-hint">
            Nhập họ tên hoặc nhiều dòng thông tin xác nhận kho (Enter để xuống
            dòng, Ctrl+Enter để lưu).
          </p>
          <textarea
            rows={3}
            className="signature-text-input"
            placeholder={'Ví dụ:\nLê Quang Thái\nG-E1 Shipping WH'}
            value={typedText}
            onChange={(e) => setTypedText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
                e.preventDefault();
                handleSave();
              }
            }}
            autoFocus
          />

          <div
            className="signature-style-options"
            role="radiogroup"
            aria-label="Kiểu chữ ký"
          >
            <button
              type="button"
              className={`signature-style-pill${textStyle === 'script' ? ' is-active' : ''}`}
              onClick={() => setTextStyle('script')}
            >
              Nét ký viết tay (ảnh)
            </button>
            <button
              type="button"
              className={`signature-style-pill${textStyle === 'italic' ? ' is-active' : ''}`}
              onClick={() => setTextStyle('italic')}
            >
              Chữ nghiêng (văn bản)
            </button>
            <button
              type="button"
              className={`signature-style-pill${textStyle === 'plain' ? ' is-active' : ''}`}
              onClick={() => setTextStyle('plain')}
            >
              Chữ thường (văn bản)
            </button>
          </div>

          <div className="signature-text-preview" aria-label="Xem trước chữ ký">
            <span className="signature-preview-caption">
              Xem trước trên biên bản
            </span>
            {typedText.trim() ? (
              <span className={`signature-preview-value is-${textStyle}`}>
                {typedText}
              </span>
            ) : (
              <span className="signature-preview-placeholder">
                Nội dung chữ ký sẽ hiển thị tại đây
              </span>
            )}
          </div>
        </div>
      )}

      <label className="signature-default-check">
        <input
          type="checkbox"
          checked={applyAsDefault}
          onChange={(e) => setApplyAsDefault(e.target.checked)}
        />
        <span>
          {isDefaultMode
            ? 'Áp dụng ngay cho tất cả biên bản đang mở (và mọi biên bản tải sau)'
            : 'Đặt làm chữ ký mặc định cho tất cả biên bản'}
        </span>
      </label>
    </Modal>
  );
}
