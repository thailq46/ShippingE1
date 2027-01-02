import {CARRIER_META} from '../constants/carriers.js';
import {parseNumeric} from './format.js';

const FALLBACK_BADGE_CLASSES = [
  'ev-carrier-dsv',
  'ev-carrier-nippon',
  'ev-carrier-jusda',
  'ev-carrier-dgf',
  'ev-carrier-itl',
  'ev-carrier-dhl',
];

function buildCarrierShortCode(name) {
  const words = String(name || '')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  if (words.length >= 2) {
    return `${words[0][0]}${words[1][0]}`.toUpperCase();
  }
  return String(name || 'CH')
    .slice(0, 3)
    .toUpperCase();
}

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

function buildCarrierCatalog(families = []) {
  if (!Array.isArray(families) || families.length === 0) {
    return CARRIER_META.map((m) => ({
      id: m.key,
      filterKey: m.key,
      label: m.label,
      short: m.short,
      badgeClass: m.badgeClass,
      template: m.template,
      matchKeywords: [m.key.toLowerCase()],
    }));
  }

  return families.map((family, idx) => {
    const staticMatch = CARRIER_META.find(
      (m) =>
        m.key.toLowerCase().includes(family.familyId.toLowerCase()) ||
        (family.matchKeywords || []).some(
          (kw) => kw.toLowerCase() === m.key.toLowerCase(),
        ),
    );

    return {
      id: family.familyId,
      filterKey: staticMatch?.key || family.name,
      label: family.name,
      short: staticMatch?.short || buildCarrierShortCode(family.name),
      badgeClass:
        staticMatch?.badgeClass ||
        FALLBACK_BADGE_CLASSES[idx % FALLBACK_BADGE_CLASSES.length],
      template: staticMatch?.template || `${family.name}.xlsx`,
      matchKeywords: family.matchKeywords || [family.name.toLowerCase()],
    };
  });
}

export function computeDashboardStats(
  trips = [],
  shipmentFiles = [],
  families = [],
  defaultSignature = null,
) {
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
  const hasDefaultSig = Boolean(
    defaultSignature &&
    ((defaultSignature.mode === 'draw' && defaultSignature.dataUrl) ||
      (defaultSignature.mode === 'text' &&
        String(defaultSignature.text || '').trim())),
  );
  const signedTrips = trips.filter((t) => {
    if (t.warehouseSignatureData || String(t.warehouseSigner || '').trim()) {
      return true;
    }
    return hasDefaultSig && !t.warehouseSignatureHidden;
  }).length;
  const totalShipmentRows = shipmentFiles.reduce(
    (sum, f) => sum + (Number.isFinite(f.rows) ? f.rows : 0),
    0,
  );
  const catalog = buildCarrierCatalog(families);
  const templateCount = catalog.length;

  const byCarrier = catalog.map((meta) => {
    const carrierTrips = trips.filter((t) => {
      if (t.templateFamilyId) return t.templateFamilyId === meta.id;
      const fwd = String(t.forwarder || '').toLowerCase();
      return (
        fwd === String(meta.filterKey || '').toLowerCase() ||
        fwd === String(meta.label || '').toLowerCase() ||
        (meta.matchKeywords || []).some((kw) => fwd.includes(kw.toLowerCase()))
      );
    });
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
      key: meta.id,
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
    .sort((a, b) => b.palletCount - a.palletCount || b.tripCount - a.tripCount);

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
