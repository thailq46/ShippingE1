import {BarChart3} from 'lucide-react';

export function CarrierRankingCard({ranking}) {
  return (
    <div className="card">
      <div className="card-header">
        <h3 className="card-title">Xếp hạng sản lượng hãng</h3>
        <span className="ev-pill neutral">Pallet</span>
      </div>

      <div className="ev-rank-list">
        {ranking.length === 0 ? (
          <div className="ev-empty">
            <div className="ev-empty-icon">
              <BarChart3 size={20} strokeWidth={1.8} />
            </div>
            <strong>Chưa có dữ liệu chuyến xe</strong>
            <span>
              Tải file TRUCK INFO để xem xếp hạng sản lượng theo hãng vận
              chuyển.
            </span>
          </div>
        ) : (
          ranking.map((c, idx) => (
            <div className="ev-rank-item" key={c.key}>
              <div className={`ev-rank-num${idx === 0 ? ' top1' : ''}`}>
                {idx + 1}
              </div>
              <div className="ev-rank-info">
                <div className="ev-rank-name">{c.label}</div>
                <div className="ev-rank-sub">
                  {c.tripCount} chuyến · {c.invoiceCount} INV
                </div>
              </div>
              <div className="ev-rank-score">{c.palletCount} PLT</div>
            </div>
          ))
        )}
      </div>
    </div>
  );
}
