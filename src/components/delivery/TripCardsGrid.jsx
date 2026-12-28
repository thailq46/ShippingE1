import {Truck} from 'lucide-react';
import {getTripMetricLabel, getTripMetricValue} from '../../utils/tripMetrics';
import {createBlankTrip} from '../../utils/blankTrip';

export function TripCardsGrid({
  trips,
  filteredTrips,
  selectedTripId,
  forwarderFilter,
  families = [],
  onSelectTrip,
}) {
  const resolveFilterLabel = () => {
    const match = families.find((f) => f.familyId === forwarderFilter);
    if (match) return match.name;
    return createBlankTrip(forwarderFilter).displayForwarder;
  };

  if (trips.length === 0) {
    const carrierName =
      forwarderFilter === 'ALL' ? '' : ` ${resolveFilterLabel()}`;
    return (
      <div
        className="trip-cards-row"
        style={{gridTemplateColumns: 'minmax(0, 1fr)'}}
      >
        <div className="card trip-empty-state">
          Chưa có chuyến{carrierName}. Tải file TRUCK INFO để tạo biên bản.
        </div>
      </div>
    );
  }

  if (filteredTrips.length === 0) {
    const hasTripsForFilter =
      forwarderFilter === 'ALL' ||
      trips.some(
        (t) =>
          t.templateFamilyId === forwarderFilter ||
          t.forwarder.toLowerCase() === forwarderFilter.toLowerCase(),
      );
    return (
      <div
        className="trip-cards-row"
        style={{gridTemplateColumns: 'minmax(0, 1fr)'}}
      >
        <div className="card trip-empty-state">
          {hasTripsForFilter
            ? 'Không tìm thấy chuyến xe phù hợp với bộ lọc hiện tại.'
            : `Chưa có chuyến ${resolveFilterLabel()} trong dữ liệu đã tải.`}
        </div>
      </div>
    );
  }

  const cols = Math.max(1, Math.ceil(filteredTrips.length / 2));

  return (
    <div
      className="trip-cards-row"
      tabIndex={0}
      aria-label="Danh sách chuyến xe, cuộn ngang để xem thêm"
      style={{gridTemplateColumns: `repeat(${cols}, minmax(240px, 1fr))`}}
    >
      {filteredTrips.map((trip) => {
        const isSelected = trip.id === selectedTripId;
        const metricLabel = `${getTripMetricValue(trip)} ${getTripMetricLabel(trip)}`;
        return (
          <div
            key={trip.id}
            id={`trip-card-${trip.id}`}
            className={`trip-card${isSelected ? ' active' : ''}`}
            onClick={() => onSelectTrip(trip.id)}
          >
            <div className="trip-card-top">
              <span className="trip-fwd">
                {trip.displayForwarder || trip.forwarder}
              </span>
              <span className="trip-tab-badge">{trip.sheetTab}</span>
            </div>
            <div className="trip-truck">
              <Truck size={14} />
              <span>
                Biển số: <strong>{trip.plate || '—'}</strong>
              </span>
            </div>
            <div className="trip-metrics">
              <span className="metric-tag">{metricLabel}</span>
              <span className="metric-tag">{trip.rows.length} INV</span>
            </div>
          </div>
        );
      })}
    </div>
  );
}
