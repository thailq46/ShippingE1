import {useCallback, useEffect, useRef, useState} from 'react';
import {useNotification} from './components/common/Notification';
import {Header} from './components/layout/Header';
import {Sidebar} from './components/layout/Sidebar';
import {LoginModal} from './components/modals/LoginModal';
import {PageSetupModal} from './components/modals/PageSetupModal';
import {ShipmentConfigModal} from './components/modals/ShipmentConfigModal';
import {SignatureModal} from './components/modals/SignatureModal';
import {TemplateModal} from './components/modals/TemplateModal';
import {useAuth} from './hooks/useAuth';
import {useDeliveryStore} from './hooks/useDeliveryStore';
import {useOrderPackingStore} from './hooks/useOrderPackingStore';
import {useSidebar} from './hooks/useSidebar';
import {useTemplateManager} from './hooks/useTemplateManager';
import {useTheme} from './hooks/useTheme';
import {DashboardPage} from './pages/DashboardPage';
import {DeliveryPage} from './pages/DeliveryPage';
import {OrderPackingPage} from './pages/OrderPackingPage';
import {SettingsPage} from './pages/SettingsPage';
import {
  isAppsScriptEnv,
  normalizeRoute,
  parseRoute,
  readCurrentRoute,
  syncBrowserRoute,
} from './utils/appRoute';

export default function App() {
  const [routeState, setRouteState] = useState(() => readCurrentRoute());
  const activeView = routeState.view;
  const opTab = routeState.opTab;
  const [templateModalOpen, setTemplateModalOpen] = useState(false);
  const [configModalOpen, setConfigModalOpen] = useState(false);
  const [pageSetupModalOpen, setPageSetupModalOpen] = useState(false);
  const [signatureTripId, setSignatureTripId] = useState(null);
  const [defaultSignatureModalOpen, setDefaultSignatureModalOpen] =
    useState(false);
  const [loginModalOpen, setLoginModalOpen] = useState(false);

  const truckInputRef = useRef(null);
  const shipmentInputRef = useRef(null);

  const {isDark, toggleTheme} = useTheme();
  const sidebar = useSidebar();
  const notification = useNotification();
  const auth = useAuth(notification.showToast);
  const templateManager = useTemplateManager(notification.showToast, auth);
  const store = useDeliveryStore(notification.showToast, templateManager);
  const orderPackingStore = useOrderPackingStore(notification.showToast, auth);

  // Hydrate dynamic global config (_AppConfig) so column changes apply without rebuilding
  useEffect(() => {
    if (!auth.isAuthConfigured) return;
    let active = true;
    auth
      .fetchAppConfig()
      .then((res) => {
        if (!active || !res?.shipmentColumnConfig) return;
        store.applyRemoteColumnConfig(res.shipmentColumnConfig);
      })
      .catch(() => {
        // Offline / legacy Code.gs safely falls back to localStorage / defaults
      });
    return () => {
      active = false;
    };
  }, [auth.isAuthConfigured]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (isAppsScriptEnv()) {
      const gasUrl = window.google?.script?.url;
      const gasHistory = window.google?.script?.history;
      if (gasUrl?.getLocation) {
        gasUrl.getLocation((loc) => {
          if (loc?.hash) {
            const parsed = parseRoute('', '', loc.hash);
            setRouteState(parsed);
          }
        });
      }
      if (gasHistory?.setChangeHandler) {
        gasHistory.setChangeHandler((e) => {
          if (e?.state?.view) {
            setRouteState(normalizeRoute(e.state.view, e.state.opTab));
          } else if (e?.location?.hash !== undefined) {
            setRouteState(parseRoute('', '', e.location.hash));
          }
        });
      }
    } else if (window.location.hash) {
      const initial = readCurrentRoute();
      syncBrowserRoute(initial.view, initial.opTab, {replace: true});
    }

    const syncFromUrl = () => {
      setRouteState(readCurrentRoute());
    };
    window.addEventListener('hashchange', syncFromUrl);
    window.addEventListener('popstate', syncFromUrl);
    return () => {
      window.removeEventListener('hashchange', syncFromUrl);
      window.removeEventListener('popstate', syncFromUrl);
    };
  }, []);

  const navigate = useCallback(
    (view, options = {}) => {
      const next = normalizeRoute(
        view,
        options.opTab ??
          (routeState.view === 'orderPacking' ? routeState.opTab : 'plan'),
      );
      setRouteState(next);
      syncBrowserRoute(next.view, next.opTab, {replace: false});
      sidebar.closeMobile();
      window.scrollTo({top: 0, behavior: 'auto'});
    },
    [routeState.view, routeState.opTab, sidebar],
  );

  const handleOpTabChange = useCallback((tab) => {
    const next = normalizeRoute('orderPacking', tab);
    setRouteState((prev) => ({view: prev.view, opTab: next.opTab}));
    syncBrowserRoute('orderPacking', next.opTab, {replace: true});
  }, []);

  const handleSelectCarrier = (carrierKey) => {
    store.setForwarderFilter(carrierKey);
    navigate('delivery');
  };

  const handleOpenTrip = (tripId) => {
    store.setForwarderFilter('ALL');
    store.setSelectedTripId(tripId);
    navigate('delivery');
  };

  const handleQuickTruckUpload = () => {
    navigate('delivery');
    window.setTimeout(() => truckInputRef.current?.click(), 40);
  };

  const handleQuickShipmentUpload = () => {
    navigate('delivery');
    window.setTimeout(() => shipmentInputRef.current?.click(), 40);
  };

  const signatureTrip = signatureTripId
    ? store.trips.find((t) => t.id === signatureTripId)
    : null;

  const currentTripSignature = signatureTrip
    ? signatureTrip.warehouseSignatureHidden
      ? null
      : signatureTrip.warehouseSignatureData
        ? {
            mode: 'draw',
            dataUrl: signatureTrip.warehouseSignatureData,
            sourceText: signatureTrip.warehouseSignatureSourceText || '',
            textStyle: signatureTrip.warehouseSignerStyle || '',
          }
        : signatureTrip.warehouseSigner
          ? {
              mode: 'text',
              text: signatureTrip.warehouseSigner,
              textStyle: signatureTrip.warehouseSignerStyle || 'plain',
            }
          : store.defaultSignature
    : null;

  return (
    <>
      <Sidebar
        activeView={activeView}
        onNavigate={navigate}
        tripCount={store.trips.length}
        packingPalletCount={orderPackingStore.checkSheetRows.length}
        templateCount={templateManager.families.length}
        hasDefaultSignature={Boolean(store.defaultSignature)}
        isSuperAdmin={Boolean(auth.isSuperAdmin)}
        isMobileOpen={sidebar.isMobileOpen}
        onCloseMobile={sidebar.closeMobile}
        onOpenTemplates={() => setTemplateModalOpen(true)}
        onOpenConfig={() =>
          auth.isSuperAdmin ? navigate('settings') : setConfigModalOpen(true)
        }
        onOpenPageSetup={() => setPageSetupModalOpen(true)}
        onOpenDefaultSignature={() => setDefaultSignatureModalOpen(true)}
      />

      <Header
        activeView={activeView}
        templateCount={templateManager.families.length}
        isCollapsed={sidebar.isCollapsed}
        isDark={isDark}
        isImportingShipment={store.isImportingShipment}
        onToggleCollapse={sidebar.toggleCollapse}
        onOpenMobile={sidebar.openMobile}
        onToggleTheme={toggleTheme}
        onOpenTemplates={() => setTemplateModalOpen(true)}
        onOpenConfig={() => setConfigModalOpen(true)}
        auth={auth}
        onOpenLogin={() => setLoginModalOpen(true)}
      />

      <main className="app-main">
        {activeView === 'dashboard' ? (
          <DashboardPage
            stats={store.dashboardStats}
            isSuperAdmin={Boolean(auth.isSuperAdmin)}
            onOpenDelivery={() => navigate('delivery')}
            onSelectCarrier={handleSelectCarrier}
            onOpenTrip={handleOpenTrip}
            onQuickTruckUpload={handleQuickTruckUpload}
            onQuickShipmentUpload={handleQuickShipmentUpload}
            onOpenTemplates={() => setTemplateModalOpen(true)}
            onOpenConfig={() =>
              auth.isSuperAdmin ? navigate('settings') : setConfigModalOpen(true)
            }
            onOpenOrderPacking={() => navigate('orderPacking')}
          />
        ) : activeView === 'settings' ? (
          <SettingsPage
            auth={auth}
            store={store}
            templateManager={templateManager}
            orderPackingStore={orderPackingStore}
            onOpenLogin={() => setLoginModalOpen(true)}
            onBackDashboard={() => navigate('dashboard')}
            showToast={notification.showToast}
          />
        ) : activeView === 'orderPacking' ? (
          <OrderPackingPage
            store={orderPackingStore}
            auth={auth}
            activeTab={opTab}
            onTabChange={handleOpTabChange}
            onOpenLogin={() => setLoginModalOpen(true)}
            onOpenSettings={() => navigate('settings')}
            showToast={notification.showToast}
          />
        ) : (
          <DeliveryPage
            store={store}
            templateManager={templateManager}
            truckInputRef={truckInputRef}
            shipmentInputRef={shipmentInputRef}
            onOpenSignature={(tripId) => setSignatureTripId(tripId)}
            onOpenPageSetup={() => setPageSetupModalOpen(true)}
            showToast={notification.showToast}
          />
        )}

        <footer className="app-footer">
          <span>Copyright © Lê Quang Thái · G-E1 Shipping WH</span>
          <span>Fushan Technology (Viet Nam) LLC</span>
        </footer>
      </main>

      <TemplateModal
        open={templateModalOpen}
        manager={templateManager}
        isAdmin={Boolean(auth.isAdmin)}
        isSuperAdmin={Boolean(auth.isSuperAdmin)}
        currentUser={auth.user}
        onClose={() => setTemplateModalOpen(false)}
        onPreviewApplied={(familyId) => {
          store.setForwarderFilter(familyId);
          navigate('delivery');
          setTemplateModalOpen(false);
        }}
        onOpenSettings={() => {
          setTemplateModalOpen(false);
          navigate('settings');
        }}
      />

      <PageSetupModal
        open={pageSetupModalOpen}
        config={store.pageSetup}
        onClose={() => setPageSetupModalOpen(false)}
        onSave={store.savePageSetup}
        onReset={store.resetPageSetup}
      />

      <ShipmentConfigModal
        open={Boolean(configModalOpen && auth.isSuperAdmin)}
        config={store.columnConfig}
        disabled={store.isImportingShipment}
        onClose={() => setConfigModalOpen(false)}
        onSave={store.saveShipmentColumnConfig}
        onReset={store.resetShipmentColumnConfig}
      />

      <SignatureModal
        open={Boolean(signatureTripId) || defaultSignatureModalOpen}
        mode={defaultSignatureModalOpen ? 'default' : 'trip'}
        initialSignature={
          defaultSignatureModalOpen
            ? store.defaultSignature
            : currentTripSignature
        }
        hasDefaultSignature={Boolean(store.defaultSignature)}
        onClose={() => {
          setSignatureTripId(null);
          setDefaultSignatureModalOpen(false);
        }}
        onSave={(signature, setAsDefault) => {
          if (defaultSignatureModalOpen) {
            store.saveDefaultSignature(signature, setAsDefault);
          } else if (signatureTripId) {
            store.saveWarehouseSignature(
              signatureTripId,
              signature,
              setAsDefault,
            );
          }
        }}
        onClearSaved={(applyToAll) => {
          if (defaultSignatureModalOpen) {
            store.saveDefaultSignature(null, applyToAll);
          } else if (signatureTripId) {
            store.saveWarehouseSignature(signatureTripId, null, false);
          }
        }}
        onError={notification.showToast}
      />

      <LoginModal
        open={loginModalOpen}
        auth={auth}
        onClose={() => setLoginModalOpen(false)}
        showToast={notification.showToast}
      />
    </>
  );
}
