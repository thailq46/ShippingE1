import {useEffect, useState} from 'react';
import {Modal} from '../common/Modal';

export function ShipmentConfigModal({
  open,
  config,
  disabled,
  onClose,
  onSave,
  onReset,
}) {
  const [form, setForm] = useState(config);

  useEffect(() => {
    if (open) setForm(config);
  }, [open, config]);

  const handleSave = async () => {
    const ok = await onSave(form);
    if (ok) onClose();
  };

  const handleReset = async () => {
    const ok = await onReset();
    if (ok) onClose();
  };

  return (
    <Modal
      id="configModal"
      open={open}
      title="Cấu hình tên cột Shipment"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Đóng
          </button>
          <button
            type="button"
            className="btn"
            disabled={disabled}
            onClick={handleReset}
          >
            Dùng mặc định
          </button>
          <button
            type="button"
            className="btn btn-primary"
            disabled={disabled}
            onClick={handleSave}
          >
            Lưu cấu hình cột
          </button>
        </>
      }
    >
      <p>
        Nhập tên tiêu đề trong file Shipment. Có thể nhập nhiều tên thay thế,
        phân cách bằng dấu phẩy. Cấu hình được lưu trên trình duyệt và tự áp
        dụng cho các file đã tải lên. Nếu có nhiều tên trùng trong cùng file,
        ưu tiên tên được liệt kê trước.
      </p>
      <div className="config-grid">
        <div className="form-group">
          <label htmlFor="shipmentDateHeaders">Cột ngày Shipment</label>
          <input
            type="text"
            id="shipmentDateHeaders"
            autoComplete="off"
            spellCheck={false}
            value={form.date}
            onChange={(e) => setForm((f) => ({...f, date: e.target.value}))}
          />
        </div>
        <div className="form-group">
          <label htmlFor="shipmentDnHeaders">Cột DN</label>
          <input
            type="text"
            id="shipmentDnHeaders"
            autoComplete="off"
            spellCheck={false}
            value={form.dn}
            onChange={(e) => setForm((f) => ({...f, dn: e.target.value}))}
          />
        </div>
        <div className="form-group">
          <label htmlFor="shipmentGpnHeaders">Cột GPN (PN)</label>
          <input
            type="text"
            id="shipmentGpnHeaders"
            autoComplete="off"
            spellCheck={false}
            value={form.gpn}
            onChange={(e) => setForm((f) => ({...f, gpn: e.target.value}))}
          />
        </div>
        <div className="form-group">
          <label htmlFor="shipmentQtyHeaders">Cột SHIPPING QTY</label>
          <input
            type="text"
            id="shipmentQtyHeaders"
            autoComplete="off"
            spellCheck={false}
            value={form.quantity}
            onChange={(e) =>
              setForm((f) => ({...f, quantity: e.target.value}))
            }
          />
        </div>
      </div>
    </Modal>
  );
}
