import {useRef, useState} from 'react';
import {Toast} from './components/common/Toast';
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
import {useToast} from './hooks/useToast';
import {DashboardPage} from './pages/DashboardPage';
import {DeliveryPage} from './pages/DeliveryPage';
import {OrderPackingPage} from './pages/OrderPackingPage';

export default function App() {
  const [activeView, setActiveView] = useState('dashboard');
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
  const toast = useToast();
  const auth = useAuth(toast.showToast);
  const templateManager = useTemplateManager(toast.showToast);
  const store = useDeliveryStore(toast.showToast, templateManager);
  const orderPackingStore = useOrderPackingStore(toast.showToast, auth);

  const navigate = (view) => {
    const allowed = ['dashboard', 'delivery', 'orderPacking'];
    setActiveView(allowed.includes(view) ? view : 'dashboard');
    sidebar.closeMobile();
    window.scrollTo({top: 0, behavior: 'auto'});
  };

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
        isMobileOpen={sidebar.isMobileOpen}
        onCloseMobile={sidebar.closeMobile}
        onOpenTemplates={() => setTemplateModalOpen(true)}
        onOpenConfig={() => setConfigModalOpen(true)}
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
            onOpenDelivery={() => navigate('delivery')}
            onSelectCarrier={handleSelectCarrier}
            onOpenTrip={handleOpenTrip}
            onQuickTruckUpload={handleQuickTruckUpload}
            onQuickShipmentUpload={handleQuickShipmentUpload}
            onOpenTemplates={() => setTemplateModalOpen(true)}
            onOpenConfig={() => setConfigModalOpen(true)}
          />
        ) : activeView === 'orderPacking' ? (
          <OrderPackingPage
            store={orderPackingStore}
            auth={auth}
            onOpenLogin={() => setLoginModalOpen(true)}
            showToast={toast.showToast}
          />
        ) : (
          <DeliveryPage
            store={store}
            templateManager={templateManager}
            truckInputRef={truckInputRef}
            shipmentInputRef={shipmentInputRef}
            onOpenSignature={(tripId) => setSignatureTripId(tripId)}
            onOpenPageSetup={() => setPageSetupModalOpen(true)}
            showToast={toast.showToast}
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
        onClose={() => setTemplateModalOpen(false)}
        onPreviewApplied={(familyId) => {
          store.setForwarderFilter(familyId);
          navigate('delivery');
          setTemplateModalOpen(false);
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
        open={configModalOpen}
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
        onError={toast.showToast}
      />

      <LoginModal
        open={loginModalOpen}
        auth={auth}
        onClose={() => setLoginModalOpen(false)}
        showToast={toast.showToast}
      />

      <Toast message={toast.message} visible={toast.visible} />
    </>
  );
}
