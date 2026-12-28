import {useRef} from 'react';
import {Modal} from '../common/Modal';

export function TemplateModal({open, templates, onClose, onSelectFile}) {
  const inputRefs = useRef({});

  return (
    <Modal
      id="templateModal"
      open={open}
      title={`Kho Template Biên Bản Giao Hàng (${templates.length} mẫu)`}
      onClose={onClose}
      footer={
        <button type="button" className="btn btn-primary" onClick={onClose}>
          Hoàn tất
        </button>
      }
    >
      {templates.map((t) => (
        <div className="tpl-row" key={t.id}>
          <div className="tpl-info">
            <span className="tpl-filename">{t.name}</span>
            <span className="tpl-status">
              Hãng: {t.fwd} &bull; {t.status}
            </span>
          </div>
          <div>
            <input
              ref={(el) => {
                inputRefs.current[t.id] = el;
              }}
              type="file"
              accept=".xlsx,.xls"
              hidden
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) onSelectFile(t.id, file.name);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              className="btn btn-sm"
              onClick={() => inputRefs.current[t.id]?.click()}
            >
              Cập nhật file
            </button>
          </div>
        </div>
      ))}
    </Modal>
  );
}
