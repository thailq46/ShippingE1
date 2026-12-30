import {FileText} from 'lucide-react';
import {
  getTripMetricLabel,
  getTripMetricValue,
  isTripMatched,
} from '../../utils/tripMetrics';

export function RecentTripsTable({trips, onOpenTrip}) {
  return (
    <div className="card">
      <div className="card-header">
        <div>
          <h3 className="card-title">Danh sách chuyến xe hiện tại</h3>
          <p className="card-subtitle">
            Đồng bộ trực tiếp từ file TRUCK INFO và SHIPMENT đã tải lên
          </p>
        </div>
        <span className="ev-pill neutral">{trips.length} chuyến</span>
      </div>

      {trips.length === 0 ? (
        <div className="ev-empty">
          <div className="ev-empty-icon">
            <FileText size={20} strokeWidth={1.8} />
          </div>
          <strong>Chưa có biên bản giao hàng nào được tạo</strong>
          <span>
            Chuyển sang mục &quot;Hệ thống Tạo Biên Bản Giao Hàng Tự Động&quot;
            hoặc bấm nút tải file Excel bên trên.
          </span>
        </div>
      ) : (
        <div className="ev-table-wrap">
          <table className="ev-table">
            <thead>
              <tr>
                <th>Hãng vận chuyển</th>
                <th>Ngày / Giờ lấy</th>
                <th>Biển số xe</th>
                <th>Tài xế</th>
                <th>Số INV</th>
                <th>Khối lượng</th>
                <th>Đối soát</th>
                <th style={{textAlign: 'right'}}>Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {trips.map((trip) => {
                const matched = isTripMatched(trip);
                const metric = `${getTripMetricValue(trip)} ${getTripMetricLabel(trip)}`;
                return (
                  <tr key={trip.id}>
                    <td>
                      <strong>{trip.displayForwarder || trip.forwarder}</strong>
                    </td>
                    <td>
                      {trip.dateStr || '—'} {trip.timeStr || ''}
                    </td>
                    <td>{trip.plate || '—'}</td>
                    <td>{trip.driver || '—'}</td>
                    <td>
                      {Array.isArray(trip.rows) ? trip.rows.length : 0} INV
                    </td>
                    <td>
                      <strong>{metric}</strong>
                    </td>
                    <td>
                      <span
                        className={`ev-pill ${matched ? 'success' : 'warning'}`}
                      >
                        {matched ? 'Đã ghép Shipment' : 'Chờ Shipment'}
                      </span>
                    </td>
                    <td style={{textAlign: 'right'}}>
                      <button
                        type="button"
                        className="btn btn-sm btn-soft"
                        onClick={() => onOpenTrip(trip.id)}
                      >
                        Mở biên bản
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
