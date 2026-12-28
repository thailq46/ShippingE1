import {CARRIER_META} from '../constants/carriers';
import {parseNumeric} from './format';

export function getTripMetricValue(trip) {
  if (!trip || trip.isBlank) return 0;
  const key = trip.metricKey || 'plts';
  return (trip.rows || []).reduce(
    (sum, row) => sum + parseNumeric(row[key]),
    0,
  );
}

export function getTripMetricLabel(trip) {
  return trip?.metricLabel || 'Pallet';
}

export function isTripMatched(trip) {
  const rows = Array.isArray(trip?.rows) ? trip.rows : [];
  if (rows.length === 0) return false;
  return rows.some((row) => {
    const hasItems =
      Array.isArray(row.shipmentItems) && row.shipmentItems.length > 0;
    const hasPn = Boolean(String(row.pn || row.item || '').trim());
    const hasQty = String(row.qty ?? '').trim() !== '';
    return hasItems || hasPn || hasQty;
  });
}

export function computeDashboardStats(trips = [], shipmentFiles = [], templates = []) {
  const totalTrips = trips.length;
  const totalInvoices = trips.reduce(
    (sum, trip) => sum + (Array.isArray(trip.rows) ? trip.rows.length : 0),
    0,
  );
  const totalPallets = trips.reduce(
    (sum, trip) => sum + getTripMetricValue(trip),
    0,
  );
  const matchedTrips = trips.filter(isTripMatched).length;
  const signedTrips = trips.filter((t) =>
    Boolean(t.warehouseSignatureData),
  ).length;
  const totalShipmentRows = shipmentFiles.reduce(
    (sum, f) => sum + (Number.isFinite(f.rows) ? f.rows : 0),
    0,
  );
  const templateCount = templates.length || CARRIER_META.length;

  const byCarrier = CARRIER_META.map((meta) => {
    const carrierTrips = trips.filter(
      (t) => String(t.forwarder || '').toLowerCase() === meta.key.toLowerCase(),
    );
    const tripCount = carrierTrips.length;
    const invoiceCount = carrierTrips.reduce(
      (s, t) => s + (Array.isArray(t.rows) ? t.rows.length : 0),
      0,
    );
    const palletCount = carrierTrips.reduce(
      (s, t) => s + getTripMetricValue(t),
      0,
    );
    const matchedCount = carrierTrips.filter(isTripMatched).length;
    const pct = totalTrips > 0 ? Math.round((tripCount / totalTrips) * 100) : 0;

    return {
      ...meta,
      tripCount,
      invoiceCount,
      palletCount,
      matchedCount,
      pct,
    };
  });

  const activeCarriers = byCarrier.filter((c) => c.tripCount > 0).length;
  const progressPct =
    totalTrips > 0 ? Math.round((matchedTrips / totalTrips) * 100) : 0;

  const ranking = byCarrier
    .filter((c) => c.tripCount > 0)
    .sort(
      (a, b) => b.palletCount - a.palletCount || b.tripCount - a.tripCount,
    );

  return {
    trips,
    totalTrips,
    totalInvoices,
    totalPallets,
    matchedTrips,
    signedTrips,
    shipmentFileCount: shipmentFiles.length,
    totalShipmentRows,
    templateCount,
    activeCarriers,
    progressPct,
    byCarrier,
    ranking,
  };
}
