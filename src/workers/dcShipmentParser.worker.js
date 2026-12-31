import { parseDcShipmentFile } from '../services/orderPacking';

self.onmessage = (event) => {
  const { id, arrayBuffer, fileName, columnMapping } = event.data || {};
  try {
    const result = parseDcShipmentFile(arrayBuffer, fileName, columnMapping);
    self.postMessage({ id, ok: true, result });
  } catch (error) {
    self.postMessage({
      id,
      ok: false,
      error:
        error instanceof Error
          ? error.message
          : 'Không đọc được file Shipment DC.',
    });
  }
};
