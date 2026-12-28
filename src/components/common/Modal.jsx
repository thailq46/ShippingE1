export function Modal({id, open, title, onClose, footer, children, boxClassName = ''}) {
  if (!open) return null;

  return (
    <div
      className="modal-backdrop open"
      id={id}
      role="dialog"
      aria-modal="true"
      aria-labelledby={`${id}-title`}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className={`modal-box ${boxClassName}`.trim()}>
        <div className="modal-header">
          <h3 id={`${id}-title`}>{title}</h3>
          <button
            className="modal-close"
            type="button"
            aria-label="Đóng"
            onClick={onClose}
          >
            &times;
          </button>
        </div>
        <div className="modal-body">{children}</div>
        {footer && <div className="modal-footer">{footer}</div>}
      </div>
    </div>
  );
}
