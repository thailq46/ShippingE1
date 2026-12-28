import {useEffect, useRef} from 'react';
import {Modal} from '../common/Modal';

export function SignatureModal({
  open,
  initialSignature,
  onClose,
  onSave,
  onError,
}) {
  const canvasRef = useRef(null);
  const drawingRef = useRef(false);
  const hasInkRef = useRef(false);

  useEffect(() => {
    if (!open) return;
    hasInkRef.current = Boolean(initialSignature);
    const frame = requestAnimationFrame(() => {
      const canvas = canvasRef.current;
      if (!canvas) return;
      const bounds = canvas.getBoundingClientRect();
      const dpr = window.devicePixelRatio || 1;
      canvas.width = Math.round(bounds.width * dpr);
      canvas.height = Math.round(bounds.height * dpr);
      const ctx = canvas.getContext('2d');
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.clearRect(0, 0, bounds.width, bounds.height);
      ctx.strokeStyle = '#111827';
      ctx.lineWidth = 2.4;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';

      if (initialSignature) {
        const img = new Image();
        img.onload = () => {
          ctx.drawImage(img, 0, 0, bounds.width, bounds.height);
        };
        img.src = initialSignature;
      }
    });
    return () => cancelAnimationFrame(frame);
  }, [open, initialSignature]);

  const getPos = (e) => {
    const bounds = canvasRef.current.getBoundingClientRect();
    return {x: e.clientX - bounds.left, y: e.clientY - bounds.top};
  };

  const handlePointerDown = (e) => {
    if (e.button !== 0 && e.pointerType === 'mouse') return;
    const canvas = canvasRef.current;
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
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    hasInkRef.current = false;
  };

  const handleSave = () => {
    if (!hasInkRef.current) {
      onError?.('Vui lòng ký trước khi lưu.');
      return;
    }
    onSave(canvasRef.current.toDataURL('image/png'));
    onClose();
  };

  return (
    <Modal
      id="signatureModal"
      open={open}
      title="Ký xác nhận của kho"
      boxClassName="signature-modal"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={handleClear}>
            Xóa chữ ký
          </button>
          <button type="button" className="btn" onClick={onClose}>
            Hủy
          </button>
          <button type="button" className="btn btn-primary" onClick={handleSave}>
            Lưu chữ ký
          </button>
        </>
      }
    >
      <p>Dùng chuột hoặc màn hình cảm ứng để ký vào khung bên dưới.</p>
      <canvas
        ref={canvasRef}
        className="signature-canvas"
        aria-label="Khung ký tên"
        onPointerDown={handlePointerDown}
        onPointerMove={handlePointerMove}
        onPointerUp={handlePointerUp}
        onPointerCancel={handlePointerUp}
        onPointerLeave={handlePointerUp}
      />
    </Modal>
  );
}
