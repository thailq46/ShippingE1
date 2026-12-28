import {Search} from 'lucide-react';
import {CARRIER_META} from '../../constants/carriers';

export function FilterBar({
  forwarderFilter,
  searchKeyword,
  onSelectForwarder,
  onSearchChange,
}) {
  return (
    <div className="filter-bar">
      <button
        type="button"
        className={`fwd-pill fwd-pill-all${forwarderFilter === 'ALL' ? ' active' : ''}`}
        onClick={() => onSelectForwarder('ALL')}
      >
        Tất cả
      </button>

      <div
        className="fwd-pills-scroll"
        tabIndex={0}
        aria-label="Danh sách hãng vận chuyển, cuộn ngang để xem thêm"
      >
        <div className="fwd-pills">
          {CARRIER_META.map((c) => (
            <button
              key={c.key}
              type="button"
              className={`fwd-pill${forwarderFilter === c.key ? ' active' : ''}`}
              onClick={() => onSelectForwarder(c.key)}
            >
              {c.pillLabel}
            </button>
          ))}
        </div>
      </div>

      <div className="search-box">
        <Search size={15} />
        <input
          type="text"
          placeholder="Tìm số INV hoặc Biển số..."
          value={searchKeyword}
          onChange={(e) => onSearchChange(e.target.value)}
        />
      </div>
    </div>
  );
}
