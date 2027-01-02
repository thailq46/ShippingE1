export const STORAGE_KEYS = {
  THEME: 'deliveryHub.theme',
  SIDEBAR_COLLAPSED: 'deliveryHub.sidebarCollapsed',
  SHIPMENT_COLUMN_CONFIG: 'deliveryNote.shipmentColumnConfig',
  DEFAULT_WAREHOUSE_SIGNATURE: 'deliveryHub.defaultWarehouseSignature.v1',
  PRINT_PAGE_SETUP: 'deliveryHub.printPageSetup.v1',

  // Phase 2 — Template Manager Local-First Storage & Sync
  TEMPLATE_DB_NAME: 'DeliveryNoteTemplatesDB',
  TEMPLATE_FAMILIES_FALLBACK: 'deliveryNote.templateFamilies.v1',
  TEMPLATE_VERSIONS_FALLBACK: 'deliveryNote.templateVersions.v1',
  TEMPLATE_SYNC_CONFIG: 'deliveryNote.templateSyncConfig.v1',

  // Order Packing module
  ORDER_PACKING_A1: 'deliveryHub.orderPacking.a1.v1',
  ORDER_PACKING_STATE: 'deliveryHub.orderPacking.state.v1',
  ORDER_PACKING_SYNC_CONFIG: 'deliveryHub.orderPacking.syncConfig.v1',
  ORDER_PACKING_COLUMN_MAPPING: 'deliveryHub.orderPacking.columnMapping.v1',
  ORDER_PACKING_ACTIVE_MODEL: 'deliveryHub.orderPacking.activeModel.v1',
  ORDER_PACKING_MODELS_CACHE: 'deliveryHub.orderPacking.modelsCache.v1',

  // Auth JWT session
  AUTH_SESSION: 'deliveryHub.auth.session.v1',
};

export const DEFAULT_SHIPMENT_COLUMN_CONFIG = {
  date: 'Pick up date, Ship Date',
  dn: 'DN',
  gpn: 'GPN',
  quantity: 'SHIPPING QTY',
};

export const DEFAULT_SYNC_CONFIG = {
  webAppUrl: '',
  apiKey: '',
  lastSyncedAt: '',
  defaultAuthor: 'Lê Quang Thái',
};

export const DEFAULT_PAGE_SETUP = {
  orientation: 'portrait',
  fitToOnePage: true,
  top: 0.3,
  bottom: 0.3,
  left: 0.25,
  right: 0.25,
  header: 0.15,
  footer: 0.15,
  centerHorizontally: true,
  centerVertically: false,
};
