export const STORAGE_KEYS = {
  THEME: 'deliveryHub.theme',
  SIDEBAR_COLLAPSED: 'deliveryHub.sidebarCollapsed',
  SHIPMENT_COLUMN_CONFIG: 'deliveryNote.shipmentColumnConfig',

  // Phase 2 — Template Manager Local-First Storage & Sync
  TEMPLATE_DB_NAME: 'DeliveryNoteTemplatesDB',
  TEMPLATE_FAMILIES_FALLBACK: 'deliveryNote.templateFamilies.v1',
  TEMPLATE_VERSIONS_FALLBACK: 'deliveryNote.templateVersions.v1',
  TEMPLATE_SYNC_CONFIG: 'deliveryNote.templateSyncConfig.v1',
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
