import {parseShipmentWorkbook} from '../services/shipmentImporter';

self.onmessage = async (event) => {
  const {id, arrayBuffer, columnConfig} = event.data || {};
  try {
    const result = await parseShipmentWorkbook(arrayBuffer, columnConfig);
    self.postMessage({id, ok: true, result});
  } catch (error) {
    self.postMessage({
      id,
      ok: false,
      error:
        error instanceof Error
          ? error.message
          : 'Không đọc được file Shipment.',
    });
  }
};
