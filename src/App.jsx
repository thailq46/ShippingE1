import {useRef, useState} from 'react';
import {Sidebar} from './components/layout/Sidebar';
import {Header} from './components/layout/Header';
import {Toast} from './components/common/Toast';
import {TemplateModal} from './components/modals/TemplateModal';
import {ShipmentConfigModal} from './components/modals/ShipmentConfigModal';
import {SignatureModal} from './components/modals/SignatureModal';
import {DashboardPage} from './pages/DashboardPage';
import {DeliveryPage} from './pages/DeliveryPage';
import {useTheme} from './hooks/useTheme';
import {useSidebar} from './hooks/useSidebar';
import {useToast} from './hooks/useToast';
import {useDeliveryStore} from './hooks/useDeliveryStore';
import {useTemplateManager} from './hooks/useTemplateManager';

export default function App() {
  const [activeView, setActiveView] = useState('dashboard');
  const [templateModalOpen, setTemplateModalOpen] = useState(false);
  const [configModalOpen, setConfigModalOpen] = useState(false);
  const [signatureTripId, setSignatureTripId] = useState(null);

  const truckInputRef = useRef(null);
  const shipmentInputRef = useRef(null);

  const {isDark, toggleTheme} = useTheme();
  const sidebar = useSidebar();
  const toast = useToast();
  const store = useDeliveryStore(toast.showToast);
  const templateManager = useTemplateManager(toast.showToast);

  const navigate = (view) => {
    setActiveView(view === 'delivery' ? 'delivery' : 'dashboard');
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

  return (
    <>
      <Sidebar
        activeView={activeView}
        onNavigate={navigate}
        tripCount={store.trips.length}
        templateCount={templateManager.groups.length}
        isMobileOpen={sidebar.isMobileOpen}
        onCloseMobile={sidebar.closeMobile}
        onOpenTemplates={() => setTemplateModalOpen(true)}
        onOpenConfig={() => setConfigModalOpen(true)}
        onToggleTheme={toggleTheme}
      />

      <Header
        activeView={activeView}
        templateCount={templateManager.groups.length}
        isCollapsed={sidebar.isCollapsed}
        isDark={isDark}
        isImportingShipment={store.isImportingShipment}
        onToggleCollapse={sidebar.toggleCollapse}
        onOpenMobile={sidebar.openMobile}
        onToggleTheme={toggleTheme}
        onOpenTemplates={() => setTemplateModalOpen(true)}
        onOpenConfig={() => setConfigModalOpen(true)}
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
        ) : (
          <DeliveryPage
            store={store}
            templateManager={templateManager}
            truckInputRef={truckInputRef}
            shipmentInputRef={shipmentInputRef}
            onOpenSignature={(tripId) => setSignatureTripId(tripId)}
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
        onPreviewApplied={(formType) => {
          const map = {
            nippon: 'Nippon Express',
            dgf: 'DGF',
            dsv: 'DSV',
            dhl: 'DHL EXPRESS',
            jusda: 'JUSDA EXPRESS',
            itl: 'ITL EXPRESS',
          };
          if (map[formType]) store.setForwarderFilter(map[formType]);
          navigate('delivery');
          setTemplateModalOpen(false);
        }}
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
        open={Boolean(signatureTripId)}
        initialSignature={signatureTrip?.warehouseSignatureData || ''}
        onClose={() => setSignatureTripId(null)}
        onSave={(dataUrl) => {
          if (signatureTripId) {
            store.saveWarehouseSignature(signatureTripId, dataUrl);
          }
        }}
        onError={toast.showToast}
      />

      <Toast message={toast.message} visible={toast.visible} />
    </>
  );
}
