import {DatePicker} from '../common/DatePicker';
import {TimePicker} from '../common/TimePicker';

export function TripDetailsEditor({
  open,
  values,
  hasDirty,
  onChangeField,
  onSave,
}) {
  return (
    <div
      className={`trip-details-collapse${open ? ' is-open' : ''}`}
      aria-hidden={!open}
    >
      <div className="trip-details-collapse-inner">
        <section className={`trip-details-editor${open ? ' is-open' : ''}`}>
          <div className="trip-details-heading">
            <strong>Thông tin chuyến</strong>
            <span>Chỉnh sửa thông tin và bấm Lưu để áp dụng</span>
          </div>

          <div className="trip-details-grid">
            <div className="trip-edit-field">
              <label htmlFor="editTripDate">Ngày</label>
              <DatePicker
                id="editTripDate"
                value={values.date}
                placeholder="Chọn ngày..."
                disabled={!open}
                ariaLabel="Ngày chuyến hàng"
                onChange={(val) => onChangeField('date', val)}
              />
            </div>
            <div className="trip-edit-field">
              <label htmlFor="editTripTime">Giờ</label>
              <TimePicker
                id="editTripTime"
                value={values.time}
                placeholder="Chọn giờ..."
                disabled={!open}
                ariaLabel="Giờ chuyến hàng"
                onChange={(val) => onChangeField('time', val)}
              />
            </div>
            <div className="trip-edit-field">
              <label htmlFor="editTripPlate">Biển số xe</label>
              <input
                id="editTripPlate"
                type="text"
                value={values.plate}
                disabled={!open}
                onChange={(e) => onChangeField('plate', e.target.value)}
              />
            </div>
            <div className="trip-edit-field">
              <label htmlFor="editTripSeal">Số seal</label>
              <input
                id="editTripSeal"
                type="text"
                value={values.seal}
                disabled={!open}
                onChange={(e) => onChangeField('seal', e.target.value)}
              />
            </div>
            <div className="trip-edit-field">
              <label htmlFor="editTripDriver">Tên tài xế</label>
              <input
                id="editTripDriver"
                type="text"
                value={values.driver}
                disabled={!open}
                onChange={(e) => onChangeField('driver', e.target.value)}
              />
            </div>
            <div className="trip-edit-field">
              <label htmlFor="editTripPhone">Số điện thoại</label>
              <input
                id="editTripPhone"
                type="tel"
                value={values.phone}
                disabled={!open}
                onChange={(e) => onChangeField('phone', e.target.value)}
              />
            </div>
            <div className="trip-edit-field">
              <label htmlFor="editTripDriverId">Số CMT lái xe</label>
              <input
                id="editTripDriverId"
                type="text"
                value={values.driverId}
                disabled={!open}
                onChange={(e) => onChangeField('driverId', e.target.value)}
              />
            </div>
          </div>

          <div className="trip-editor-footer">
            <span aria-live="polite" className={hasDirty ? 'is-dirty' : ''}>
              {hasDirty ? 'Có thay đổi chưa lưu' : ''}
            </span>
            <button
              type="button"
              className="btn btn-sm btn-primary"
              disabled={!open}
              onClick={onSave}
            >
              Lưu thông tin
            </button>
          </div>
        </section>
      </div>
    </div>
  );
}
