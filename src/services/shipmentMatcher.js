import {normalizeKey} from './shipmentImporter.js';

export function buildShipmentIndex(shipmentFiles) {
  const index = new Map();
  shipmentFiles.forEach((file) => {
    (file.items || []).forEach((item) => {
      const shipmentKey = `${item.dnKey}\u001f${item.shipmentDateKey}`;
      let partsByGpn = index.get(shipmentKey);
      if (!partsByGpn) {
        partsByGpn = new Map();
        index.set(shipmentKey, partsByGpn);
      }
      const existing = partsByGpn.get(item.gpnKey);
      if (existing) {
        existing.qty += item.qty;
      } else {
        partsByGpn.set(item.gpnKey, {
          pn: item.gpn,
          qty: item.qty,
        });
      }
    });
  });
  return index;
}

export function applyShipmentIndexToTrips(trips, shipmentIndex) {
  let matchedInvoices = 0;
  let totalInvoices = 0;

  const updatedTrips = trips.map((trip) => {
    const pickupDateKey = normalizeKey(trip.dateStr);
    const updatedRows = trip.rows.map((row) => {
      totalInvoices += 1;
      const dnKey = normalizeKey(row.dnn || row.inv);
      const partsByGpn = shipmentIndex.get(`${dnKey}\u001f${pickupDateKey}`);
      const shipmentItems = partsByGpn
        ? Array.from(partsByGpn.values()).map((part) => ({
            pn: part.pn,
            qty: part.qty,
          }))
        : [];
      if (shipmentItems.length > 0) matchedInvoices += 1;

      const singleItem = shipmentItems.length === 1 ? shipmentItems[0] : null;
      return {
        ...row,
        shipmentItems,
        pn: singleItem ? singleItem.pn : '',
        item: singleItem ? singleItem.pn : '',
        qty: singleItem ? String(singleItem.qty) : '',
      };
    });
    return {...trip, rows: updatedRows};
  });

  return {trips: updatedTrips, matchedInvoices, totalInvoices};
}

export function computeModelTotalsForTrip(trips, selectedTripId) {
  if (!trips || trips.length === 0) return [];
  const selectedTrip =
    trips.find((trip) => trip.id === selectedTripId) || trips[0];
  const selectedDateKey = normalizeKey(selectedTrip.dateStr);
  const tripsForDate = trips.filter(
    (trip) => normalizeKey(trip.dateStr) === selectedDateKey,
  );
  const totalsByModel = new Map();

  tripsForDate.forEach((trip) => {
    trip.rows.forEach((row) => {
      const model = String(row.loose == null ? '' : row.loose).trim();
      const modelKey = model ? normalizeKey(model) : '__missing_model__';
      (row.shipmentItems || []).forEach((item) => {
        const quantity = Number(item.qty);
        if (!Number.isFinite(quantity)) return;
        const existing = totalsByModel.get(modelKey);
        if (existing) existing.quantity += quantity;
        else {
          totalsByModel.set(modelKey, {
            model: model || 'Thiếu tên model (Loose CTNs)',
            quantity,
            missingModel: !model,
          });
        }
      });
    });
  });

  return Array.from(totalsByModel.values()).sort((left, right) => {
    if (left.missingModel !== right.missingModel) {
      return left.missingModel ? 1 : -1;
    }
    return left.model.localeCompare(right.model, 'vi', {
      numeric: true,
      sensitivity: 'base',
    });
  });
}
