import {DEFAULT_SHIPMENT_COLUMN_CONFIG} from '../constants/storageKeys.js';

/**
 * Single centralized entry point for all environment-based default configs.
 * Dynamic values (shipmentColumnConfig, sheet names, users, roles) live on
 * Google Sheets (_AppConfig / Users) so changing them never requires rebuilding.
 */
const ENV = (typeof import.meta !== 'undefined' && import.meta.env) || {};

export const APP_ENV_CONFIG = {
  authWebAppUrl: String(ENV.VITE_AUTH_WEB_APP_URL || '').trim(),
  authApiKey: String(ENV.VITE_AUTH_API_KEY || '').trim(),
  orderPackingWebAppUrl: String(
    ENV.VITE_ORDER_PACKING_WEB_APP_URL || '',
  ).trim(),
  orderPackingApiKey: String(
    ENV.VITE_ORDER_PACKING_API_KEY || '',
  ).trim(),
  orderPackingA1Sheet:
    String(ENV.VITE_ORDER_PACKING_A1_SHEET || '').trim() || 'A1',
  orderPackingPlanSheet:
    String(ENV.VITE_ORDER_PACKING_PLAN_SHEET || '').trim() ||
    'Plan ship',
};

export const DEFAULT_AUTH_CONFIG = {
  webAppUrl: APP_ENV_CONFIG.authWebAppUrl,
  apiKey: APP_ENV_CONFIG.authApiKey,
};

export const DEFAULT_TEMPLATE_SYNC_CONFIG = {
  webAppUrl: APP_ENV_CONFIG.authWebAppUrl,
  apiKey: APP_ENV_CONFIG.authApiKey,
};

export const DEFAULT_ORDER_PACKING_CONFIG = {
  webAppUrl: APP_ENV_CONFIG.orderPackingWebAppUrl,
  apiKey: APP_ENV_CONFIG.orderPackingApiKey,
  a1SheetName: APP_ENV_CONFIG.orderPackingA1Sheet,
  planSheetName: APP_ENV_CONFIG.orderPackingPlanSheet,
  lastSyncedAt: '',
  spreadsheetName: '',
  disconnected: false,
};

export const DEFAULT_DYNAMIC_APP_CONFIG = {
  shipmentColumnConfig: {...DEFAULT_SHIPMENT_COLUMN_CONFIG},
  orderPacking: {
    a1SheetName: APP_ENV_CONFIG.orderPackingA1Sheet,
    planSheetName: APP_ENV_CONFIG.orderPackingPlanSheet,
  },
};

export function isSuperAdminRole(role) {
  return String(role || '').toLowerCase() === 'super_admin';
}

export function isAdminRole(role) {
  const r = String(role || '').toLowerCase();
  return r === 'admin' || r === 'super_admin';
}

export function getRoleLabel(role) {
  const r = String(role || '').toLowerCase();
  if (r === 'super_admin') return 'Super Admin';
  if (r === 'admin') return 'Admin';
  return 'User';
}
