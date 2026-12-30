export function TripDetailsEditor({
  open,
  values,
  hasDirty,
  onChangeField,
  onSave,
}) {
  return (
    <section
      className={`trip-details-editor${open ? ' is-open' : ''}`}
      hidden={!open}
    >
      <div className="trip-details-heading">
        <strong>Thông tin chuyến</strong>
        <span>Chỉnh sửa thông tin và bấm Lưu để áp dụng</span>
      </div>

      <div className="trip-details-grid">
        <div className="trip-edit-field">
          <label htmlFor="editTripDate">Ngày</label>
          <input
            id="editTripDate"
            type="date"
            value={values.date}
            onChange={(e) => onChangeField('date', e.target.value)}
          />
        </div>
        <div className="trip-edit-field">
          <label htmlFor="editTripTime">Giờ</label>
          <input
            id="editTripTime"
            type="time"
            value={values.time}
            onChange={(e) => onChangeField('time', e.target.value)}
          />
        </div>
        <div className="trip-edit-field">
          <label htmlFor="editTripPlate">Biển số xe</label>
          <input
            id="editTripPlate"
            type="text"
            value={values.plate}
            onChange={(e) => onChangeField('plate', e.target.value)}
          />
        </div>
        <div className="trip-edit-field">
          <label htmlFor="editTripSeal">Số seal</label>
          <input
            id="editTripSeal"
            type="text"
            value={values.seal}
            onChange={(e) => onChangeField('seal', e.target.value)}
          />
        </div>
        <div className="trip-edit-field">
          <label htmlFor="editTripDriver">Tên tài xế</label>
          <input
            id="editTripDriver"
            type="text"
            value={values.driver}
            onChange={(e) => onChangeField('driver', e.target.value)}
          />
        </div>
        <div className="trip-edit-field">
          <label htmlFor="editTripPhone">Số điện thoại</label>
          <input
            id="editTripPhone"
            type="tel"
            value={values.phone}
            onChange={(e) => onChangeField('phone', e.target.value)}
          />
        </div>
        <div className="trip-edit-field">
          <label htmlFor="editTripDriverId">Số CMT lái xe</label>
          <input
            id="editTripDriverId"
            type="text"
            value={values.driverId}
            onChange={(e) => onChangeField('driverId', e.target.value)}
          />
        </div>
      </div>

      <div className="trip-editor-footer">
        <span aria-live="polite">{hasDirty ? 'Có thay đổi chưa lưu' : ''}</span>
        <button
          type="button"
          className="btn btn-sm btn-primary"
          onClick={onSave}
        >
          Lưu thông tin
        </button>
      </div>
    </section>
  );
}
