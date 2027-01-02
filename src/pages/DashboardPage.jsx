import {CarrierProgressCard} from '../components/dashboard/CarrierProgressCard';
import {CarrierRankingCard} from '../components/dashboard/CarrierRankingCard';
import {HeroCard} from '../components/dashboard/HeroCard';
import {QuickActionsCard} from '../components/dashboard/QuickActionsCard';
import {RecentTripsTable} from '../components/dashboard/RecentTripsTable';
import {StatsGrid} from '../components/dashboard/StatsGrid';

export function DashboardPage({
  stats,
  isSuperAdmin = false,
  onOpenDelivery,
  onSelectCarrier,
  onOpenTrip,
  onQuickTruckUpload,
  onQuickShipmentUpload,
  onOpenTemplates,
  onOpenConfig,
  onOpenOrderPacking,
}) {
  return (
    <section className="view-section active" aria-label="Dashboard">
      <div className="ev-dashboard">
        <HeroCard
          stats={stats}
          onOpenDelivery={onOpenDelivery}
          onQuickTruckUpload={onQuickTruckUpload}
        />

        <StatsGrid stats={stats} />

        <div className="ev-main-grid">
          <CarrierProgressCard
            carriers={stats.byCarrier}
            onSelectCarrier={onSelectCarrier}
            onViewAll={onOpenDelivery}
          />

          <div className="ev-side-stack">
            <CarrierRankingCard ranking={stats.ranking} />
            <QuickActionsCard
              templateCount={stats.templateCount}
              isSuperAdmin={isSuperAdmin}
              onUploadTruck={onQuickTruckUpload}
              onUploadShipment={onQuickShipmentUpload}
              onOpenTemplates={onOpenTemplates}
              onOpenConfig={onOpenConfig}
              onOpenOrderPacking={onOpenOrderPacking}
            />
          </div>
        </div>

        <RecentTripsTable trips={stats.trips} onOpenTrip={onOpenTrip} />
      </div>
    </section>
  );
}
