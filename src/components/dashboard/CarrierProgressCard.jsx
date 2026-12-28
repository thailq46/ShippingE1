export function CarrierProgressCard({
  carriers,
  onSelectCarrier,
  onViewAll,
}) {
  return (
    <div className="card">
      <div className="card-header">
        <div>
          <h3 className="card-title">Tiến độ theo hãng vận chuyển</h3>
          <p className="card-subtitle">
            Bấm vào một hãng để mở biên bản tương ứng
          </p>
        </div>
        <button type="button" className="btn btn-sm" onClick={onViewAll}>
          Xem tất cả
        </button>
      </div>

      <ul className="ev-progress-list">
        {carriers.map((c) => {
          const isZero = c.tripCount === 0;
          const metaLine = isZero
            ? `Mẫu: ${c.template} · Chưa có chuyến`
            : `${c.tripCount} chuyến · ${c.palletCount} Pallet · ${c.invoiceCount} INV · ${c.matchedCount}/${c.tripCount} đã ghép`;

          return (
            <li key={c.key}>
              <button
                type="button"
                className="ev-progress-row"
                onClick={() => onSelectCarrier(c.key)}
              >
                <div className={`ev-carrier-badge ${c.badgeClass}`}>
                  {c.short}
                </div>
                <div className="ev-progress-body">
                  <div className="ev-progress-top">
                    <span className="ev-progress-name">{c.label}</span>
                    <span
                      className={`ev-progress-pct${isZero ? ' is-zero' : ''}`}
                    >
                      {c.pct}%
                    </span>
                  </div>
                  <div className="ev-progress-bar-space">
                    <div className="ev-progress-track thin">
                      <div
                        className="ev-progress-fill"
                        style={{width: `${c.pct}%`}}
                      />
                    </div>
                  </div>
                  <p className="ev-progress-meta">{metaLine}</p>
                </div>
              </button>
            </li>
          );
        })}
      </ul>
    </div>
  );
}
