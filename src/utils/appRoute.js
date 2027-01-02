export const ORDER_PACKING_TABS = ['plan', 'pk', 'summary', 'a1'];
export const APP_VIEWS = ['dashboard', 'delivery', 'orderPacking', 'settings'];
const ROUTE_STORAGE_KEY = 'deliveryhub_route_v1';

export function isAppsScriptEnv() {
  if (typeof window === 'undefined') return false;
  if (window.google?.script?.history || window.google?.script?.run) {
    return true;
  }
  const host = String(window.location?.hostname || '').toLowerCase();
  const path = String(window.location?.pathname || '').toLowerCase();
  return (
    host.endsWith('.googleusercontent.com') ||
    host === 'script.google.com' ||
    path.includes('usercodeapppanel')
  );
}

export function normalizeRoute(view, opTab = 'plan') {
  const safeView = APP_VIEWS.includes(view) ? view : 'dashboard';
  const safeTab = ORDER_PACKING_TABS.includes(opTab) ? opTab : 'plan';
  return {view: safeView, opTab: safeTab};
}

export function parseRoute(pathname = '', search = '', hash = '') {
  const rawPath = String(pathname || '')
    .split('?')[0]
    .replace(/^\/+|\/+$/g, '')
    .trim();
  const lowerPath = rawPath.toLowerCase();
  const isGasPath =
    lowerPath.includes('usercodeapppanel') ||
    lowerPath.startsWith('macros/s/') ||
    lowerPath.endsWith('/exec') ||
    lowerPath.endsWith('/dev');

  const cleanHash = String(hash || '')
    .replace(/^#\/?/, '')
    .split('?')[0]
    .trim();

  const source = !isGasPath && rawPath ? rawPath : cleanHash;
  const segments = source
    .split('/')
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);

  const params = new URLSearchParams(String(search || '').replace(/^\?/, ''));
  const queryTab = String(params.get('tab') || '').toLowerCase();
  const queryView = String(params.get('view') || '').toLowerCase();

  const first = segments[0] || queryView;
  const second = segments[1] || queryTab;

  if (first === 'delivery' || second === 'delivery') {
    return {view: 'delivery', opTab: 'plan'};
  }
  if (first === 'settings' || second === 'settings') {
    return {view: 'settings', opTab: 'plan'};
  }
  if (
    first === 'order-packing' ||
    first === 'orderpacking' ||
    second === 'order-packing' ||
    second === 'orderpacking'
  ) {
    const tabCandidate =
      first === 'order-packing' || first === 'orderpacking'
        ? second || queryTab
        : queryTab;
    return {
      view: 'orderPacking',
      opTab: ORDER_PACKING_TABS.includes(tabCandidate) ? tabCandidate : 'plan',
    };
  }
  if (cleanHash && !isGasPath && rawPath) {
    return parseRoute('', search, cleanHash);
  }
  return {view: 'dashboard', opTab: 'plan'};
}

// Single-segment paths keep relative `base: './'` assets valid everywhere
export function buildRouteUrl(view, opTab = 'plan') {
  const route = normalizeRoute(view, opTab);
  if (route.view === 'delivery') return '/delivery';
  if (route.view === 'settings') return '/settings';
  if (route.view === 'orderPacking') {
    return route.opTab === 'plan'
      ? '/order-packing'
      : `/order-packing?tab=${route.opTab}`;
  }
  return '/';
}

// Hash string for Google Apps Script `google.script.history`
export function buildRouteHash(view, opTab = 'plan') {
  const route = normalizeRoute(view, opTab);
  if (route.view === 'delivery') return 'delivery';
  if (route.view === 'settings') return 'settings';
  if (route.view === 'orderPacking') {
    return route.opTab === 'plan'
      ? 'order-packing'
      : `order-packing/${route.opTab}`;
  }
  return '';
}

function saveStoredRoute(route) {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(ROUTE_STORAGE_KEY, JSON.stringify(route));
    }
  } catch {
    // ignore storage restrictions
  }
}

function readStoredRoute() {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const raw = window.localStorage.getItem(ROUTE_STORAGE_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      return normalizeRoute(parsed?.view, parsed?.opTab);
    }
  } catch {
    // ignore storage restrictions
  }
  return null;
}

export function readCurrentRoute() {
  if (typeof window === 'undefined') {
    return {view: 'dashboard', opTab: 'plan'};
  }
  const fromUrl = parseRoute(
    window.location.pathname,
    window.location.search,
    window.location.hash,
  );
  if (isAppsScriptEnv() && fromUrl.view === 'dashboard' && !window.location.hash) {
    return readStoredRoute() || fromUrl;
  }
  return fromUrl;
}

export function syncBrowserRoute(view, opTab = 'plan', {replace = false} = {}) {
  const route = normalizeRoute(view, opTab);
  saveStoredRoute(route);
  if (typeof window === 'undefined') return;

  if (isAppsScriptEnv()) {
    const hash = buildRouteHash(route.view, route.opTab);
    const gasHistory = window.google?.script?.history;
    try {
      if (gasHistory) {
        if (replace) gasHistory.replace(route, {}, hash);
        else gasHistory.push(route, {}, hash);
        return;
      }
      const targetHash = hash ? `#/${hash}` : '#/';
      if (window.location.hash !== targetHash) {
        window.location.hash = targetHash;
      }
    } catch {
      // safe fallback: localStorage already saved
    }
    return;
  }

  try {
    const nextUrl = buildRouteUrl(route.view, route.opTab);
    const curUrl = `${window.location.pathname}${window.location.search}`;
    if (curUrl !== nextUrl || window.location.hash) {
      if (replace) window.history.replaceState(null, '', nextUrl);
      else window.history.pushState(null, '', nextUrl);
    }
  } catch {
    // fallback if environment forbids pushState
  }
}
