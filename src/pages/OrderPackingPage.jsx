import {
  AlertTriangle,
  CheckCircle2,
  ClipboardPaste,
  Columns3,
  Database,
  Download,
  FileSpreadsheet,
  Layers,
  Loader2,
  Package,
  Pencil,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Sheet,
  Table2,
  Trash2,
  Upload,
} from 'lucide-react';
import { useEffect, useMemo, useRef, useState } from 'react';
import { Modal } from '../components/common/Modal';
import { Select } from '../components/common/Select';
import { DcShipmentImportModal } from '../components/order-packing/DcShipmentImportModal';
import {
  buildMultiPalletColorMap,
  buildMultiPalletGroupKey,
  formatDisplayDate,
  formatShortDate,
  parsePastedPlanRows,
  splitQtyIntoPallets,
} from '../services/orderPacking';

const PAGE_SIZE = 80;

const fmtNum = (n) => Number(n || 0).toLocaleString('en-US');

const EMPTY_PLAN_FORM = {
  id: '',
  shipDate: '',
  sku: '',
  qty: '',
  dn: '',
  remark: '',
  country: '',
  forwarder: '',
  ncuCu: 'CU',
};

const EMPTY_A1_FORM = {
  id: '',
  model: 'CGY4',
  sku: '',
  ct: 10,
  boxPerLayer: 24,
  layerPerPallet: 4,
  boxSize: '',
  palletSize: 'Pallet gỗ 1200x1000',
  emptyBoxDim: '',
  lidDim: '',
  sleeveDim: '',
  cornerTop1Dim: '',
  cornerTop2Dim: '',
  cornerSideDim: '',
};

function cycleVX(current) {
  if (!current) return 'V';
  if (String(current).toUpperCase() === 'V') return 'X';
  return '';
}

function VxButton({ value, onClick, title }) {
  const v = String(value || '').toUpperCase();
  return (
    <button
      type="button"
      className={`op-vx-btn${v === 'V' ? ' is-v' : v === 'X' ? ' is-x' : ''}`}
      title={title || 'Nhấn để đổi: Trống → V → X'}
      onClick={onClick}
    >
      {v || '·'}
    </button>
  );
}

export function OrderPackingPage({ store, showToast }) {
  const fileInputRef = useRef(null);
  const a1FileInputRef = useRef(null);

  const [activeTab, setActiveTab] = useState('plan'); // 'plan' | 'pk' | 'summary' | 'a1'
  const [dragOver, setDragOver] = useState(false);

  // Filters
  const [searchQuery, setSearchQuery] = useState('');
  const [weekFilter, setWeekFilter] = useState('ALL');
  const [dateFilter, setDateFilter] = useState('ALL');
  const [fwdFilter, setFwdFilter] = useState('ALL');
  const [countryFilter, setCountryFilter] = useState('ALL');
  const [typeFilter, setTypeFilter] = useState('ALL');
  const [layerFilter, setLayerFilter] = useState('ALL');
  const [a1Search, setA1Search] = useState('');
  const [showCheckCols, setShowCheckCols] = useState(false);

  // Pagination
  const [planPage, setPlanPage] = useState(1);
  const [pkPage, setPkPage] = useState(1);
  const [a1Page, setA1Page] = useState(1);

  // Modals
  const [pasteModalOpen, setPasteModalOpen] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [pasteReplace, setPasteReplace] = useState(false);

  const [planModalOpen, setPlanModalOpen] = useState(false);
  const [planForm, setPlanForm] = useState(EMPTY_PLAN_FORM);

  const [a1ModalOpen, setA1ModalOpen] = useState(false);
  const [a1Form, setA1Form] = useState(EMPTY_A1_FORM);

  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [exportSheets, setExportSheets] = useState({
    a1: true,
    planShip: true,
    checkSheet: true,
    summary: true,
  });

  // DC Shipment -> Order Packing modal
  const [dcModalOpen, setDcModalOpen] = useState(false);

  // Google Sheets sync modal
  const [gsModalOpen, setGsModalOpen] = useState(false);
  const [gsForm, setGsForm] = useState({
    webAppUrl: store.syncConfig?.webAppUrl || '',
    apiKey: store.syncConfig?.apiKey || '',
    a1SheetName: store.syncConfig?.a1SheetName || 'A1',
    planSheetName: store.syncConfig?.planSheetName || 'Plan ship',
    autoRefreshSec: store.syncConfig?.autoRefreshSec ?? 60,
    refreshOnFocus: store.syncConfig?.refreshOnFocus ?? true,
  });
  const [gsWantA1, setGsWantA1] = useState(true);
  const [gsWantPlan, setGsWantPlan] = useState(true);
  const [gsPlanMode, setGsPlanMode] = useState('replace');
  const [gsKeepOverrides, setGsKeepOverrides] = useState(true);
  const [gsTesting, setGsTesting] = useState(false);
  const [gsStatus, setGsStatus] = useState(null); // { type: 'ok'|'err', text: string }

  const openGsModal = () => {
    setGsForm({
      webAppUrl: store.syncConfig?.webAppUrl || '',
      apiKey: store.syncConfig?.apiKey || '',
      a1SheetName: store.syncConfig?.a1SheetName || 'A1',
      planSheetName: store.syncConfig?.planSheetName || 'Plan ship',
      autoRefreshSec: store.syncConfig?.autoRefreshSec ?? 60,
      refreshOnFocus: store.syncConfig?.refreshOnFocus ?? true,
    });
    setGsStatus(null);
    setGsModalOpen(true);
  };

  const handleTestGs = async () => {
    setGsTesting(true);
    setGsStatus(null);
    try {
      const info = await store.testSyncConnection(gsForm);
      setGsStatus({
        type: 'ok',
        text: `Kết nối OK: "${info.spreadsheetName}" · A1: ${info.a1SheetFound || 'chưa thấy'} (${info.a1LastRow} dòng) · Plan ship: ${info.planSheetFound || 'chưa thấy'} (${info.planLastRow} dòng).`,
      });
    } catch (err) {
      setGsStatus({ type: 'err', text: err?.message || String(err) });
    } finally {
      setGsTesting(false);
    }
  };

  const handleSyncGs = async () => {
    setGsStatus(null);
    try {
      const res = await store.syncFromGoogleSheets({
        overrideConfig: gsForm,
        wantA1: gsWantA1,
        wantPlan: gsWantPlan,
        planMode: gsPlanMode,
        keepCheckOverrides: gsKeepOverrides,
      });
      if (res) {
        setGsModalOpen(false);
        if (gsWantPlan && res.loadedPlanCount > 0) {
          setActiveTab('plan');
        } else if (gsWantA1 && !gsWantPlan) {
          setActiveTab('a1');
        }
      }
    } catch (err) {
      setGsStatus({ type: 'err', text: err?.message || String(err) });
    }
  };

  const formatSyncedAt = (iso) => {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleString('vi-VN');
  };

  // Reset pagination on filter changes
  useEffect(() => {
    setPlanPage(1);
    setPkPage(1);
  }, [searchQuery, weekFilter, dateFilter, fwdFilter, countryFilter, typeFilter, layerFilter]);

  useEffect(() => {
    setA1Page(1);
  }, [a1Search]);

  const handleFileChange = async (e, mode = 'auto') => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const info = await store.importExcelFile(file, mode);
    if (info && info.planCount > 0 && mode !== 'a1Only') {
      setActiveTab('plan');
    }
  };

  const handleDrop = async (e) => {
    e.preventDefault();
    setDragOver(false);
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    const info = await store.importExcelFile(file, 'auto');
    if (info && info.planCount > 0) {
      setActiveTab('plan');
    }
  };

  // Filtered datasets
  const matchesCommonFilters = (row) => {
    if (weekFilter !== 'ALL' && row.week !== weekFilter) return false;
    if (dateFilter !== 'ALL' && row.shipDate !== dateFilter) return false;
    if (fwdFilter !== 'ALL' && row.forwarder !== fwdFilter) return false;
    if (countryFilter !== 'ALL' && row.country !== countryFilter) return false;
    if (typeFilter !== 'ALL' && row.ncuCu !== typeFilter) return false;
    const q = searchQuery.trim().toLowerCase();
    if (q) {
      const hay = [
        row.sku,
        row.keySku,
        row.dn,
        row.remark,
        row.palletId,
        row.forwarder,
        row.country,
        row.checker,
      ]
        .join(' ')
        .toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  };

  const filteredPlanRows = useMemo(
    () =>
      store.planRows.filter((row) => {
        if (!matchesCommonFilters(row)) return false;
        if (layerFilter === 'MISSING' && !row.missingMaster) return false;
        return true;
      }),
    [store.planRows, weekFilter, dateFilter, fwdFilter, countryFilter, typeFilter, layerFilter, searchQuery],
  );

  const filteredPkRows = useMemo(
    () =>
      store.checkSheetRows.filter((row) => {
        if (!matchesCommonFilters(row)) return false;
        if (layerFilter === 'FULL' && !row.isFullPallet) return false;
        if (layerFilter === 'NON_FULL' && row.isFullPallet) return false;
        if (layerFilter === 'MISSING' && !row.missingMaster) return false;
        return true;
      }),
    [store.checkSheetRows, weekFilter, dateFilter, fwdFilter, countryFilter, typeFilter, layerFilter, searchQuery],
  );

  const pkGroupColorMap = useMemo(
    () => buildMultiPalletColorMap(store.checkSheetRows, { startIndex: 0 }),
    [store.checkSheetRows],
  );

  const filteredA1Rows = useMemo(() => {
    const q = a1Search.trim().toLowerCase();
    if (!q) return store.a1Rows;
    return store.a1Rows.filter((r) =>
      [r.sku, r.model, r.palletSize, r.boxSize].join(' ').toLowerCase().includes(q),
    );
  }, [store.a1Rows, a1Search]);

  const planTotalPages = Math.max(1, Math.ceil(filteredPlanRows.length / PAGE_SIZE));
  const pkTotalPages = Math.max(1, Math.ceil(filteredPkRows.length / PAGE_SIZE));
  const a1TotalPages = Math.max(1, Math.ceil(filteredA1Rows.length / PAGE_SIZE));

  const visiblePlanRows = filteredPlanRows.slice(
    (planPage - 1) * PAGE_SIZE,
    planPage * PAGE_SIZE,
  );
  const visiblePkRows = filteredPkRows.slice(
    (pkPage - 1) * PAGE_SIZE,
    pkPage * PAGE_SIZE,
  );
  const visibleA1Rows = filteredA1Rows.slice(
    (a1Page - 1) * PAGE_SIZE,
    a1Page * PAGE_SIZE,
  );

  // Totals for filtered views
  const filteredPlanQty = useMemo(
    () => filteredPlanRows.reduce((s, r) => s + (Number(r.qty) || 0), 0),
    [filteredPlanRows],
  );
  const filteredPkTotals = useMemo(
    () =>
      filteredPkRows.reduce(
        (acc, r) => {
          acc.qty += Number(r.palletQty) || 0;
          acc.empty += Number(r.emptyBoxes) || 0;
          acc.filled += Number(r.filledBoxes) || 0;
          acc.total += Number(r.totalBoxes) || 0;
          return acc;
        },
        { qty: 0, empty: 0, filled: 0, total: 0 },
      ),
    [filteredPkRows],
  );

  // Paste preview
  const pastedPreviewRows = useMemo(
    () => (pasteText.trim() ? parsePastedPlanRows(pasteText) : []),
    [pasteText],
  );

  const hasActiveFilters =
    weekFilter !== 'ALL' ||
    dateFilter !== 'ALL' ||
    fwdFilter !== 'ALL' ||
    countryFilter !== 'ALL' ||
    typeFilter !== 'ALL' ||
    layerFilter !== 'ALL' ||
    Boolean(searchQuery.trim());

  const resetFilters = () => {
    setSearchQuery('');
    setWeekFilter('ALL');
    setDateFilter('ALL');
    setFwdFilter('ALL');
    setCountryFilter('ALL');
    setTypeFilter('ALL');
    setLayerFilter('ALL');
  };

  // Select options
  const weekOptions = [
    { value: 'ALL', label: 'Mọi tuần' },
    ...store.filterOptions.weeks.map((w) => ({ value: w, label: w })),
  ];
  const dateOptions = [
    { value: 'ALL', label: 'Mọi ngày ship' },
    ...store.filterOptions.dates.map((d) => ({ value: d, label: formatDisplayDate(d) })),
  ];
  const fwdOptions = [
    { value: 'ALL', label: 'Mọi Forwarder' },
    ...store.filterOptions.forwarders.map((f) => ({ value: f, label: f })),
  ];
  const countryOptions = [
    { value: 'ALL', label: 'Mọi thị trường' },
    ...store.filterOptions.countries.map((c) => ({ value: c, label: c })),
  ];
  const typeOptions = [
    { value: 'ALL', label: 'CU & NCU' },
    ...store.filterOptions.types.map((t) => ({ value: t, label: t })),
  ];
  const layerOptions = [
    { value: 'ALL', label: 'Mọi loại pallet' },
    { value: 'FULL', label: 'Full Pallet (-)' },
    { value: 'NON_FULL', label: 'Non Full Pallet' },
    { value: 'MISSING', label: 'Thiếu Master A1' },
  ];

  // Plan row submit
  const handleSavePlanForm = (e) => {
    e.preventDefault();
    if (!planForm.sku.trim()) {
      showToast?.('Vui lòng nhập Mã hàng (SKU).');
      return;
    }
    store.addOrUpdatePlanRow({
      ...planForm,
      qty: Number(planForm.qty) || 0,
    });
    setPlanModalOpen(false);
    setPlanForm(EMPTY_PLAN_FORM);
  };

  // A1 row submit
  const handleSaveA1Form = (e) => {
    e.preventDefault();
    const ok = store.upsertA1Row({
      ...a1Form,
      ct: Number(a1Form.ct) || 0,
      boxPerLayer: Number(a1Form.boxPerLayer) || 0,
      layerPerPallet: Number(a1Form.layerPerPallet) || 0,
    });
    if (ok) {
      setA1ModalOpen(false);
      setA1Form(EMPTY_A1_FORM);
    }
  };

  const handleConfirmPaste = () => {
    const added = store.importPastedRows(pasteText, pasteReplace);
    if (added > 0) {
      setPasteText('');
      setPasteModalOpen(false);
      setActiveTab('plan');
    }
  };

  const handleConfirmExport = async () => {
    setExportModalOpen(false);
    await store.exportExcel(exportSheets);
  };

  return (
    <div className="op-page">
      {/* Hidden file inputs */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        style={{ display: 'none' }}
        onChange={(e) => handleFileChange(e, 'auto')}
      />
      <input
        ref={a1FileInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        style={{ display: 'none' }}
        onChange={(e) => handleFileChange(e, 'a1Only')}
      />

      {/* Hero Header */}
      <section className="op-hero-card">
        <div className="op-hero-left">
          <div className="op-hero-title-row">
            <h2 className="op-hero-title">Order Packing &amp; Chia Pallet</h2>
            <span className="op-project-pill" title="Tên Project trên Check sheet PK">
              Project:
              <input
                type="text"
                className="op-project-input"
                value={store.projectName}
                onChange={(e) => store.setProjectName(e.target.value)}
                aria-label="Tên Project"
              />
            </span>
            {store.isLiveDb && (
              <span
                className={`op-live-badge${
                  store.syncStatus === 'syncing'
                    ? ' is-syncing'
                    : store.syncStatus === 'error'
                      ? ' is-err'
                      : ''
                }`}
                title="Đang đọc trực tiếp từ Google Sheets (không lưu cache A1/Plan ship vào localStorage)"
              >
                <span
                  className={`op-sync-dot${
                    store.syncStatus === 'error'
                      ? ' is-err'
                      : store.syncStatus === 'connected'
                        ? ' is-live'
                        : ''
                  }`}
                />
                {store.syncStatus === 'syncing'
                  ? 'Đang đồng bộ DB...'
                  : store.syncStatus === 'error'
                    ? 'Lỗi kết nối DB'
                    : 'Live DB'}
              </span>
            )}
          </div>
          <p className="op-hero-sub">
            {store.isLiveDb
              ? `Kết nối trực tiếp Google Sheets${
                  store.syncConfig?.spreadsheetName
                    ? `: ${store.syncConfig.spreadsheetName}`
                    : ''
                }${
                  store.syncConfig?.lastSyncedAt
                    ? ` · Cập nhật lúc ${formatSyncedAt(store.syncConfig.lastSyncedAt)}`
                    : ''
                }${
                  Number(store.syncConfig?.autoRefreshSec) > 0
                    ? ` · Tự làm mới mỗi ${store.syncConfig.autoRefreshSec}s`
                    : ''
                }`
              : store.lastFileName
                ? `Nguồn gần nhất: ${store.lastFileName}`
                : 'Kết nối Google Sheets Live DB hoặc nạp file Excel → tự động tính công thức & tách pallet (lẻ trước, chẵn sau).'}
          </p>
        </div>

        <div className="op-hero-actions">
          <button
            type="button"
            className="btn btn-sm btn-primary"
            onClick={() => setDcModalOpen(true)}
            title="Chọn file Shipment DC → lọc ngày tuần sau → ghi tiếp vào Plan ship & chia Check sheet PK"
          >
            <FileSpreadsheet size={15} />
            Làm từ file DC
          </button>

          {store.isLiveDb && (
            <button
              type="button"
              className="btn btn-sm"
              disabled={store.isSyncing}
              onClick={() =>
                store.syncFromGoogleSheets({
                  wantA1: true,
                  wantPlan: true,
                  planMode: 'replace',
                  keepCheckOverrides: true,
                })
              }
              title="Làm mới dữ liệu trực tiếp từ Google Sheets"
            >
              <RefreshCw size={14} className={store.isSyncing ? 'op-spin' : ''} />
              Làm mới
            </button>
          )}

          <button
            type="button"
            className="btn btn-sm"
            disabled={store.isSyncing}
            onClick={openGsModal}
            title={
              store.isLiveDb
                ? 'Cấu hình kết nối Live DB Google Sheets'
                : 'Kết nối trực tiếp Google Sheets (Live DB)'
            }
          >
            <Sheet size={15} />
            {store.isLiveDb ? 'Cài đặt DB' : 'Google Sheets'}
            {store.isLiveDb && (
              <span
                className={`op-sync-dot${
                  store.syncStatus === 'error'
                    ? ' is-err'
                    : store.syncStatus === 'connected'
                      ? ' is-live'
                      : ''
                }`}
                aria-hidden="true"
              />
            )}
          </button>

          <button
            type="button"
            className="btn btn-sm"
            disabled={store.isImporting}
            onClick={() => fileInputRef.current?.click()}
          >
            {store.isImporting ? (
              <Loader2 size={15} className="op-spin" />
            ) : (
              <Upload size={15} />
            )}
            Tải Excel
          </button>

          <button
            type="button"
            className="btn btn-sm"
            onClick={() => setPasteModalOpen(true)}
          >
            <ClipboardPaste size={15} />
            Dán từ Excel
          </button>

          <button
            type="button"
            className="btn btn-sm"
            disabled={store.isExporting || (!store.planRows.length && !store.a1Rows.length)}
            onClick={() => setExportModalOpen(true)}
          >
            {store.isExporting ? (
              <Loader2 size={15} className="op-spin" />
            ) : (
              <Download size={15} />
            )}
            Xuất Excel
          </button>
        </div>
      </section>

      {/* Live DB Error Banner */}
      {store.isLiveDb && store.syncStatus === 'error' && store.syncError && (
        <div className="op-live-banner" role="alert">
          <span>
            <strong>Mất kết nối Google Sheets DB:</strong> {store.syncError}
          </span>
          <button
            type="button"
            className="btn btn-sm"
            disabled={store.isSyncing}
            onClick={() =>
              store.syncFromGoogleSheets({
                wantA1: true,
                wantPlan: true,
                planMode: 'replace',
                keepCheckOverrides: true,
              })
            }
          >
            <RefreshCw size={13} className={store.isSyncing ? 'op-spin' : ''} />
            Thử lại
          </button>
        </div>
      )}

      {/* KPI Cards */}
      <section className="op-kpi-grid" aria-label="Thống kê nhanh Order Packing">
        <div className="op-kpi-card">
          <div className="op-kpi-label">
            <span>Tổng SL Plan ship</span>
            <FileSpreadsheet size={14} />
          </div>
          <div className="op-kpi-value">{fmtNum(store.stats.totalPlanQty)}</div>
          <div className="op-kpi-meta">{fmtNum(store.stats.totalPlanRows)} dòng DN</div>
        </div>

        <div className="op-kpi-card">
          <div className="op-kpi-label">
            <span>Pallet đã chia</span>
            <Layers size={14} />
          </div>
          <div className="op-kpi-value">{fmtNum(store.stats.totalPallets)}</div>
          <div className="op-kpi-meta">
            {fmtNum(store.stats.fullPallets)} Full · {fmtNum(store.stats.nonFullPallets)} lẻ
          </div>
        </div>

        <div className="op-kpi-card">
          <div className="op-kpi-label">
            <span>Tổng số hộp (R)</span>
            <Package size={14} />
          </div>
          <div className="op-kpi-value">{fmtNum(store.stats.totalBoxes)}</div>
          <div className="op-kpi-meta">
            {fmtNum(store.stats.totalFilledBoxes)} có hàng · {fmtNum(store.stats.totalEmptyBoxes)} hộp trống
          </div>
        </div>

        <div
          className={`op-kpi-card${store.stats.diffQty !== 0 ? ' is-warn' : store.stats.totalPlanRows > 0 ? ' is-ok' : ''}`}
        >
          <div className="op-kpi-label">
            <span>Khớp Plan ↔ PK</span>
            {store.stats.diffQty !== 0 ? (
              <AlertTriangle size={14} />
            ) : (
              <CheckCircle2 size={14} />
            )}
          </div>
          <div className="op-kpi-value">
            {store.stats.diffQty === 0
              ? '0'
              : `${store.stats.diffQty > 0 ? '+' : ''}${fmtNum(store.stats.diffQty)}`}
          </div>
          <div className="op-kpi-meta">
            Check sheet PK: {fmtNum(store.stats.totalPkQty)}
          </div>
        </div>

        <div
          className={`op-kpi-card${store.stats.missingMasterRows > 0 ? ' is-warn' : ''}`}
        >
          <div className="op-kpi-label">
            <span>Master A1</span>
            <Database size={14} />
          </div>
          <div className="op-kpi-value">{fmtNum(store.stats.masterCount)}</div>
          <div className="op-kpi-meta">
            {store.stats.missingMasterRows > 0
              ? `${store.stats.missingMasterRows} dòng chưa có trong A1`
              : 'Đầy đủ quy cách SKU'}
          </div>
        </div>
      </section>

      {/* Tabs Bar */}
      <div className="op-tabs-bar">
        <div className="op-tabs" role="tablist" aria-label="Chế độ xem Order Packing">
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'plan'}
            className={`op-tab${activeTab === 'plan' ? ' active' : ''}`}
            onClick={() => setActiveTab('plan')}
          >
            <FileSpreadsheet size={15} />
            Plan ship
            <span className="op-tab-count">{store.planRows.length}</span>
          </button>

          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'pk'}
            className={`op-tab${activeTab === 'pk' ? ' active' : ''}`}
            onClick={() => setActiveTab('pk')}
          >
            <Layers size={15} />
            Check sheet PK
            <span className="op-tab-count">{store.checkSheetRows.length}</span>
          </button>

          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'summary'}
            className={`op-tab${activeTab === 'summary' ? ' active' : ''}`}
            onClick={() => setActiveTab('summary')}
          >
            <Table2 size={15} />
            Tổng hợp (Sheet4)
          </button>

          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'a1'}
            className={`op-tab${activeTab === 'a1' ? ' active' : ''}`}
            onClick={() => setActiveTab('a1')}
          >
            <Database size={15} />
            Master A1
            <span className="op-tab-count">{store.a1Rows.length}</span>
          </button>
        </div>

        {(activeTab === 'plan' || activeTab === 'pk') && store.planRows.length > 0 && (
          <div className="op-toolbar-right">
            {activeTab === 'plan' && (
              <>
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={() => {
                    setPlanForm(EMPTY_PLAN_FORM);
                    setPlanModalOpen(true);
                  }}
                >
                  <Plus size={14} />
                  Thêm dòng
                </button>
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={() => {
                    if (
                      window.confirm(
                        'Xóa toàn bộ Plan ship & Check sheet PK hiện tại? (Master A1 vẫn được giữ lại.)',
                      )
                    ) {
                      store.clearPlanShip();
                    }
                  }}
                >
                  <Trash2 size={14} />
                  Xóa Plan
                </button>
              </>
            )}
            {activeTab === 'pk' && (
              <button
                type="button"
                className={`btn btn-sm${showCheckCols ? ' btn-primary' : ''}`}
                onClick={() => setShowCheckCols((v) => !v)}
              >
                <Columns3 size={14} />
                {showCheckCols ? 'Thu gọn cột check (S:AJ)' : 'Mở cột check kho (S:AJ)'}
              </button>
            )}
          </div>
        )}
      </div>

      {/* Empty Upload Dropzone when no Plan ship data */}
      {(activeTab === 'plan' || activeTab === 'pk' || activeTab === 'summary') &&
        store.planRows.length === 0 && (
          <div
            className={`op-dropzone${dragOver ? ' is-dragover' : ''}`}
            role="button"
            tabIndex={0}
            onClick={() => fileInputRef.current?.click()}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') fileInputRef.current?.click();
            }}
            onDragOver={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={handleDrop}
          >
            <div className="op-dropzone-icon">
              {store.isImporting ? (
                <Loader2 size={22} className="op-spin" />
              ) : (
                <Upload size={22} />
              )}
            </div>
            <div className="op-dropzone-title">
              Kéo thả file Excel Order Packing hoặc file Shipment DC vào đây
            </div>
            <div className="op-dropzone-desc">
              Hỗ trợ file đầy đủ (<code>A1</code>, <code>Plan ship</code>,{' '}
              <code>Check sheet PK</code>) hoặc file Shipment lẻ của DC. Dữ liệu{' '}
              <strong>Master A1</strong> hiện có: <strong>{store.a1Rows.length} SKU</strong>.
            </div>
            <div
              className="op-dropzone-actions"
              onClick={(e) => e.stopPropagation()}
            >
              <button
                type="button"
                className="btn btn-sm btn-primary"
                onClick={openGsModal}
              >
                <Sheet size={14} />
                Tải từ Google Sheets
              </button>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => fileInputRef.current?.click()}
              >
                <Upload size={14} />
                Chọn file Excel
              </button>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => setPasteModalOpen(true)}
              >
                <ClipboardPaste size={14} />
                Dán cột vàng từ Excel
              </button>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => {
                  setPlanForm(EMPTY_PLAN_FORM);
                  setPlanModalOpen(true);
                }}
              >
                <Plus size={14} />
                Nhập tay 1 dòng
              </button>
            </div>
          </div>
        )}

      {/* ---------------- TAB 1: PLAN SHIP ---------------- */}
      {activeTab === 'plan' && store.planRows.length > 0 && (
        <section className="op-panel">
          <div className="op-toolbar">
            <div className="op-filters">
              <div className="op-search-box">
                <Search size={14} className="op-search-icon" />
                <input
                  type="text"
                  className="op-search-input"
                  placeholder="Tìm DN, Mã hàng, Remark..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={weekFilter}
                  options={weekOptions}
                  onChange={setWeekFilter}
                  ariaLabel="Lọc tuần"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={dateFilter}
                  options={dateOptions}
                  onChange={setDateFilter}
                  ariaLabel="Lọc ngày ship"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={fwdFilter}
                  options={fwdOptions}
                  onChange={setFwdFilter}
                  ariaLabel="Lọc Forwarder"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={countryFilter}
                  options={countryOptions}
                  onChange={setCountryFilter}
                  ariaLabel="Lọc thị trường"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={typeFilter}
                  options={typeOptions}
                  onChange={setTypeFilter}
                  ariaLabel="Lọc CU/NCU"
                />
              </div>
              {hasActiveFilters && (
                <button type="button" className="btn btn-sm" onClick={resetFilters}>
                  <RotateCcw size={13} />
                  Xóa lọc
                </button>
              )}
            </div>
          </div>

          <div className="op-legend-row">
            <div className="op-legend-items">
              <span className="op-legend-item">
                <span className="op-swatch op-swatch-yellow" />
                Cột vàng: Nhập / copy từ file Shipment DC
              </span>
              <span className="op-legend-item">
                <span className="op-swatch op-swatch-formula" />
                Cột còn lại: Tự động tính công thức từ Master A1 (đã sửa tra cứu Pallet size cho JP)
              </span>
            </div>
            <span>
              Đang lọc: <strong>{fmtNum(filteredPlanRows.length)}</strong> dòng · Tổng Q&apos;ty:{' '}
              <strong>{fmtNum(filteredPlanQty)}</strong>
            </span>
          </div>

          <div className="op-table-wrap">
            <table className="op-table">
              <thead>
                <tr>
                  <th className="sticky-col-1">#</th>
                  <th>Key SKU</th>
                  <th>Week</th>
                  <th className="is-input-col">Ship date</th>
                  <th>Model</th>
                  <th>Model+Des</th>
                  <th className="is-input-col">Mã hàng</th>
                  <th className="is-input-col">Q&apos;ty</th>
                  <th className="is-input-col">DN</th>
                  <th className="is-input-col">REMARK</th>
                  <th className="is-input-col">Country</th>
                  <th className="is-input-col">Fowarder</th>
                  <th className="is-calc-col">CT</th>
                  <th className="is-calc-col">Box chẵn</th>
                  <th className="is-calc-col">Box lẻ</th>
                  <th className="is-calc-col">Box/layer</th>
                  <th className="is-calc-col">Layer/PL</th>
                  <th className="is-calc-col">Box/PL</th>
                  <th className="is-calc-col">Q&apos;ty/full PL</th>
                  <th className="is-calc-col">Số PL tách</th>
                  <th className="is-calc-col">Pallet size</th>
                  <th className="is-input-col">NCU/CU</th>
                  <th>Sửa</th>
                </tr>
              </thead>
              <tbody>
                {visiblePlanRows.map((row, idx) => {
                  const rowNum = (planPage - 1) * PAGE_SIZE + idx + 1;
                  const splitPreview = splitQtyIntoPallets(row.qty, row.qtyPerFullPL);
                  return (
                    <tr
                      key={row.id}
                      className={row.missingMaster ? 'is-missing' : ''}
                    >
                      <td className="ctr sticky-col-1">{rowNum}</td>
                      <td className="mono">
                        {row.keySku}
                        {row.hasJpSpec && (
                          <>
                            {' '}
                            <span className="op-badge op-badge-info">JP</span>
                          </>
                        )}
                        {row.missingMaster && (
                          <>
                            {' '}
                            <span className="op-badge op-badge-error">Thiếu A1</span>
                          </>
                        )}
                      </td>
                      <td className="ctr">{row.week}</td>
                      <td className="ctr is-input-cell">{formatDisplayDate(row.shipDate)}</td>
                      <td className="ctr">{row.model || '-'}</td>
                      <td className="ctr">{row.modelDes || '-'}</td>
                      <td className="mono is-input-cell">{row.sku}</td>
                      <td className="num is-input-cell">
                        <strong>{fmtNum(row.qty)}</strong>
                      </td>
                      <td className="mono is-input-cell">{row.dn}</td>
                      <td className="is-input-cell">{row.remark}</td>
                      <td className="ctr is-input-cell">{row.country}</td>
                      <td className="ctr is-input-cell">{row.forwarder}</td>
                      <td className="ctr">{row.ct || '-'}</td>
                      <td className="num">{row.ct ? fmtNum(row.fullBoxes) : '-'}</td>
                      <td className="num">{row.ct ? fmtNum(row.oddBoxes) : '-'}</td>
                      <td className="ctr">{row.boxPerLayer || '-'}</td>
                      <td className="ctr">{row.layerPerFullPL || '-'}</td>
                      <td className="ctr">{row.boxPerFullPL || '-'}</td>
                      <td className="num">
                        {row.qtyPerFullPL ? fmtNum(row.qtyPerFullPL) : '-'}
                      </td>
                      <td
                        className="ctr"
                        title={splitPreview.map((p) => `${p.qty} (${p.layer})`).join(' + ')}
                      >
                        <span
                          className={`op-badge ${
                            splitPreview.length > 1 ? 'op-badge-info' : 'op-badge-neutral'
                          }`}
                        >
                          {splitPreview.length} PL
                        </span>
                      </td>
                      <td>{row.palletSize || '-'}</td>
                      <td className="ctr is-input-cell">{row.ncuCu}</td>
                      <td className="ctr">
                        <button
                          type="button"
                          className="op-row-btn"
                          title="Chỉnh sửa dòng"
                          onClick={() => {
                            setPlanForm({
                              id: row.id,
                              shipDate: row.shipDate,
                              sku: row.sku,
                              qty: String(row.qty),
                              dn: row.dn,
                              remark: row.remark,
                              country: row.country,
                              forwarder: row.forwarder,
                              ncuCu: row.ncuCu,
                            });
                            setPlanModalOpen(true);
                          }}
                        >
                          <Pencil size={13} />
                        </button>
                        <button
                          type="button"
                          className="op-row-btn is-danger"
                          title="Xóa dòng"
                          onClick={() => store.deletePlanRow(row.id)}
                        >
                          <Trash2 size={13} />
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="op-pagination">
            <span>
              Hiển thị {(planPage - 1) * PAGE_SIZE + 1}–
              {Math.min(planPage * PAGE_SIZE, filteredPlanRows.length)} /{' '}
              {fmtNum(filteredPlanRows.length)} dòng
            </span>
            <div className="op-page-btns">
              <button
                type="button"
                className="btn btn-sm"
                disabled={planPage <= 1}
                onClick={() => setPlanPage((p) => Math.max(1, p - 1))}
              >
                Trước
              </button>
              <span>
                Trang {planPage}/{planTotalPages}
              </span>
              <button
                type="button"
                className="btn btn-sm"
                disabled={planPage >= planTotalPages}
                onClick={() => setPlanPage((p) => Math.min(planTotalPages, p + 1))}
              >
                Sau
              </button>
            </div>
          </div>
        </section>
      )}

      {/* ---------------- TAB 2: CHECK SHEET PK ---------------- */}
      {activeTab === 'pk' && store.planRows.length > 0 && (
        <section className="op-panel">
          <div className="op-toolbar">
            <div className="op-filters">
              <div className="op-search-box">
                <Search size={14} className="op-search-icon" />
                <input
                  type="text"
                  className="op-search-input"
                  placeholder="Tìm DN, SKU, Remark, Pallet ID..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={dateFilter}
                  options={dateOptions}
                  onChange={setDateFilter}
                  ariaLabel="Lọc ngày ship"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={fwdFilter}
                  options={fwdOptions}
                  onChange={setFwdFilter}
                  ariaLabel="Lọc Forwarder"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={countryFilter}
                  options={countryOptions}
                  onChange={setCountryFilter}
                  ariaLabel="Lọc thị trường"
                />
              </div>
              <div className="op-filter-select">
                <Select
                  size="compact"
                  value={layerFilter}
                  options={layerOptions}
                  onChange={setLayerFilter}
                  ariaLabel="Lọc loại pallet"
                />
              </div>
              {hasActiveFilters && (
                <button type="button" className="btn btn-sm" onClick={resetFilters}>
                  <RotateCcw size={13} />
                  Xóa lọc
                </button>
              )}
            </div>
          </div>

          <div className="op-legend-row">
            <div className="op-legend-items">
              <span className="op-legend-item">
                <span className="op-swatch op-swatch-nonfull" />
                Quy tắc chia: Phần lẻ (<strong>Non Full Pallet</strong>) đứng trước → Full Pallet (<strong>-</strong>) đứng sau.
              </span>
              <span className="op-legend-item">
                <span className="op-swatch op-swatch-grouped" />
                Cùng màu = cùng <strong>SKU + DN</strong> nhiều pallet
              </span>
              <span>
                DHL Express → <strong>Hộp trống = 0</strong>
              </span>
            </div>
            <span>
              Lọc: <strong>{fmtNum(filteredPkRows.length)}</strong> pallet · SL:{' '}
              <strong>{fmtNum(filteredPkTotals.qty)}</strong> · Hộp:{' '}
              <strong>{fmtNum(filteredPkTotals.filled)}</strong> có hàng +{' '}
              <strong>{fmtNum(filteredPkTotals.empty)}</strong> trống ={' '}
              <strong>{fmtNum(filteredPkTotals.total)}</strong>
            </span>
          </div>

          <div className="op-table-wrap">
            <table className="op-table">
              <thead>
                <tr>
                  <th className="sticky-col-1">NO</th>
                  <th>Người kiểm tra</th>
                  <th>Phân loại JP</th>
                  <th>Ngày</th>
                  <th>Model</th>
                  <th>Mã hàng</th>
                  <th>DN</th>
                  <th>Thị trường</th>
                  <th>NCU/CU</th>
                  <th>Remark</th>
                  <th>LAYER</th>
                  <th>Type (CT)</th>
                  <th>Forwarder</th>
                  <th className="is-calc-col">SL Pallet (O)</th>
                  <th className="is-calc-col">Hộp trống (P)</th>
                  <th className="is-calc-col">Hộp có hàng (Q)</th>
                  <th className="is-calc-col">Tổng hộp (R)</th>
                  {showCheckCols && (
                    <>
                      <th className="is-check-col">Cân nặng (S)</th>
                      <th className="is-check-col">Số Pallet / ID (T)</th>
                      <th className="is-check-col" title="Tem OVERPACK & cháy nổ (lần 1)">
                        OVPK1
                      </th>
                      <th className="is-check-col" title="Packing List (lần 1)">
                        PKL1
                      </th>
                      <th className="is-check-col" title="Tem địa chỉ - IMEI (lần 1)">
                        IMEI1
                      </th>
                      <th className="is-check-col" title="SL thực tế vs tem (lần 1)">
                        SL1
                      </th>
                      <th className="is-check-col">Cao1</th>
                      <th className="is-check-col">Dài1</th>
                      <th className="is-check-col">Rộng1</th>
                      <th>In tem</th>
                      <th>Dán tem</th>
                      <th className="is-check2-col" title="Tem OVERPACK & cháy nổ (lần 2)">
                        OVPK2
                      </th>
                      <th className="is-check2-col" title="Packing List (lần 2)">
                        PKL2
                      </th>
                      <th className="is-check2-col" title="Tem địa chỉ - IMEI (lần 2)">
                        IMEI2
                      </th>
                      <th className="is-check2-col" title="SL thực tế vs tem (lần 2)">
                        SL2
                      </th>
                      <th className="is-check2-col">Cao2</th>
                      <th className="is-check2-col">Dài2</th>
                      <th className="is-check2-col">Rộng2</th>
                    </>
                  )}
                  <th>Khôi phục</th>
                </tr>
              </thead>
              <tbody>
                {visiblePkRows.map((row) => {
                  const groupBg = !row.missingMaster
                    ? pkGroupColorMap.get(buildMultiPalletGroupKey(row))
                    : null;
                  return (
                    <tr
                      key={row.id}
                      className={`${row.missingMaster ? 'is-missing ' : ''}${!row.isFullPallet ? 'is-nonfull ' : ''}${groupBg ? 'is-pk-grouped' : ''}`}
                      style={groupBg ? { '--op-group-bg': groupBg } : undefined}
                    >
                    <td className="ctr sticky-col-1">{row.no}</td>
                    <td className="ctr">
                      <input
                        type="text"
                        className="op-inline-input"
                        value={row.checker || ''}
                        placeholder="..."
                        onChange={(e) =>
                          store.updatePkField(row.overrideKey, 'checker', e.target.value)
                        }
                      />
                    </td>
                    <td className="ctr">{row.boxPerLayerJp || '-'}</td>
                    <td className="ctr">{formatDisplayDate(row.shipDate)}</td>
                    <td className="ctr">{row.model || '-'}</td>
                    <td className="mono">{row.sku}</td>
                    <td className="mono">
                      {row.dn}
                      {row.palletTotalOfDn > 1 && (
                        <>
                          {' '}
                          <span className="op-badge op-badge-neutral">
                            {row.palletIndex}/{row.palletTotalOfDn}
                          </span>
                        </>
                      )}
                    </td>
                    <td className="ctr">{row.country}</td>
                    <td className="ctr">{row.ncuCu}</td>
                    <td>
                      <input
                        type="text"
                        className="op-inline-input is-wide"
                        value={row.remark || ''}
                        placeholder="Ghi chú..."
                        onChange={(e) =>
                          store.updatePkField(row.overrideKey, 'manualRemark', e.target.value)
                        }
                      />
                    </td>
                    <td className="ctr col-layer">
                      <span
                        className={`op-badge ${
                          row.isFullPallet ? 'op-badge-full' : 'op-badge-nonfull'
                        }`}
                      >
                        {row.isFullPallet ? 'Full (-)' : 'Non Full Pallet'}
                      </span>
                    </td>
                    <td className="ctr">{row.ct || '-'}</td>
                    <td className="ctr">{row.forwarder}</td>
                    <td className="num">
                      <input
                        type="number"
                        className="op-inline-input is-num"
                        value={row.palletQty}
                        onChange={(e) =>
                          store.updatePkField(
                            row.overrideKey,
                            'palletQtyOverride',
                            e.target.value,
                          )
                        }
                        title={
                          row.isQtyOverridden
                            ? `Đã sửa tay (tự động: ${row.originalPalletQty})`
                            : 'Có thể sửa tay số lượng pallet nếu cần'
                        }
                      />
                    </td>
                    <td className="num">{fmtNum(row.emptyBoxes)}</td>
                    <td className="num">{fmtNum(row.filledBoxes)}</td>
                    <td className="num">
                      <strong>{fmtNum(row.totalBoxes)}</strong>
                    </td>

                    {showCheckCols && (
                      <>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.weight || ''}
                            placeholder="kg"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'weight', e.target.value)
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input is-wide"
                            value={row.palletId || ''}
                            placeholder="ID..."
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'palletId', e.target.value)
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkOverpack1}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkOverpack1',
                                cycleVX(row.checkOverpack1),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkPackingList1}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkPackingList1',
                                cycleVX(row.checkPackingList1),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkAddressImei1}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkAddressImei1',
                                cycleVX(row.checkAddressImei1),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkQtyMatch1}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkQtyMatch1',
                                cycleVX(row.checkQtyMatch1),
                              )
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.height1 || ''}
                            placeholder="cm"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'height1', e.target.value)
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.length1 || ''}
                            placeholder="cm"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'length1', e.target.value)
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.width1 || ''}
                            placeholder="cm"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'width1', e.target.value)
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.printLabel}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'printLabel',
                                cycleVX(row.printLabel),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.pasteLabel}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'pasteLabel',
                                cycleVX(row.pasteLabel),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkOverpack2}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkOverpack2',
                                cycleVX(row.checkOverpack2),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkPackingList2}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkPackingList2',
                                cycleVX(row.checkPackingList2),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkAddressImei2}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkAddressImei2',
                                cycleVX(row.checkAddressImei2),
                              )
                            }
                          />
                        </td>
                        <td className="ctr">
                          <VxButton
                            value={row.checkQtyMatch2}
                            onClick={() =>
                              store.updatePkField(
                                row.overrideKey,
                                'checkQtyMatch2',
                                cycleVX(row.checkQtyMatch2),
                              )
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.height2 || ''}
                            placeholder="cm"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'height2', e.target.value)
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.length2 || ''}
                            placeholder="cm"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'length2', e.target.value)
                            }
                          />
                        </td>
                        <td>
                          <input
                            type="text"
                            className="op-inline-input"
                            value={row.width2 || ''}
                            placeholder="cm"
                            onChange={(e) =>
                              store.updatePkField(row.overrideKey, 'width2', e.target.value)
                            }
                          />
                        </td>
                      </>
                    )}

                    <td className="ctr">
                      {row.isQtyOverridden ? (
                        <button
                          type="button"
                          className="op-row-btn"
                          title={`Khôi phục SL tự động (${row.originalPalletQty})`}
                          onClick={() => store.resetPkOverride(row.overrideKey)}
                        >
                          <RotateCcw size={13} />
                        </button>
                      ) : (
                        <span style={{ color: 'var(--text-light)' }}>—</span>
                      )}
                    </td>
                  </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="op-pagination">
            <span>
              Hiển thị {(pkPage - 1) * PAGE_SIZE + 1}–
              {Math.min(pkPage * PAGE_SIZE, filteredPkRows.length)} /{' '}
              {fmtNum(filteredPkRows.length)} pallet
            </span>
            <div className="op-page-btns">
              <button
                type="button"
                className="btn btn-sm"
                disabled={pkPage <= 1}
                onClick={() => setPkPage((p) => Math.max(1, p - 1))}
              >
                Trước
              </button>
              <span>
                Trang {pkPage}/{pkTotalPages}
              </span>
              <button
                type="button"
                className="btn btn-sm"
                disabled={pkPage >= pkTotalPages}
                onClick={() => setPkPage((p) => Math.min(pkTotalPages, p + 1))}
              >
                Sau
              </button>
            </div>
          </div>
        </section>
      )}

      {/* ---------------- TAB 3: SUMMARY MATRIX (Sheet4) ---------------- */}
      {activeTab === 'summary' && store.planRows.length > 0 && (
        <section className="op-panel">
          <div className="op-legend-row">
            <span>
              Ma trận tổng hợp số lượng từ <strong>Check sheet PK</strong> theo{' '}
              <strong>Mã hàng × Ngày ship</strong> (tương đương sheet{' '}
              <code>Sheet4</code>).
            </span>
            <span>
              <strong>{store.summaryMatrix.rows.length}</strong> SKU ·{' '}
              <strong>{store.summaryMatrix.dates.length}</strong> ngày · Tổng:{' '}
              <strong>{fmtNum(store.summaryMatrix.grandTotal)}</strong>
            </span>
          </div>

          <div className="op-table-wrap">
            <table className="op-table">
              <thead>
                <tr>
                  <th className="sticky-col-1">Mã hàng / Ngày ship</th>
                  {store.summaryMatrix.dates.map((d) => (
                    <th key={d} className="is-calc-col">
                      {formatShortDate(d)}
                    </th>
                  ))}
                  <th className="is-input-col">Tổng</th>
                </tr>
              </thead>
              <tbody>
                {store.summaryMatrix.rows.map((row) => (
                  <tr key={row.sku}>
                    <td className="mono sticky-col-1">
                      <strong>{row.sku}</strong>
                    </td>
                    {store.summaryMatrix.dates.map((d) => {
                      const v = row.values[d] || 0;
                      return (
                        <td
                          key={d}
                          className={`num ${v > 0 ? 'op-matrix-cell-nonzero' : 'op-matrix-cell-zero'}`}
                        >
                          {v > 0 ? fmtNum(v) : '—'}
                        </td>
                      );
                    })}
                    <td className="num">
                      <strong>{fmtNum(row.rowTotal)}</strong>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr>
                  <td className="sticky-col-1">Tổng cộng</td>
                  {store.summaryMatrix.dates.map((d) => (
                    <td key={d} className="num">
                      {fmtNum(store.summaryMatrix.colTotals[d] || 0)}
                    </td>
                  ))}
                  <td className="num">{fmtNum(store.summaryMatrix.grandTotal)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      )}

      {/* ---------------- TAB 4: MASTER A1 ---------------- */}
      {activeTab === 'a1' && (
        <section className="op-panel">
          <div className="op-toolbar">
            <div className="op-filters">
              <div className="op-search-box">
                <Search size={14} className="op-search-icon" />
                <input
                  type="text"
                  className="op-search-input"
                  placeholder="Tìm SKU, Model, Pallet size..."
                  value={a1Search}
                  onChange={(e) => setA1Search(e.target.value)}
                />
              </div>
            </div>
            <div className="op-toolbar-right">
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => a1FileInputRef.current?.click()}
              >
                <Upload size={14} />
                Nạp sheet A1 từ Excel
              </button>
              <button
                type="button"
                className="btn btn-sm btn-primary"
                onClick={() => {
                  setA1Form(EMPTY_A1_FORM);
                  setA1ModalOpen(true);
                }}
              >
                <Plus size={14} />
                Thêm SKU
              </button>
            </div>
          </div>

          {store.a1Rows.length === 0 ? (
            <div className="op-empty">
              Chưa có dữ liệu Master A1. Hãy nhấn <strong>Nạp sheet A1 từ Excel</strong> hoặc{' '}
              <strong>Tải Excel</strong> file Order Packing đầy đủ để lưu vào trình duyệt.
            </div>
          ) : (
            <>
              <div className="op-table-wrap">
                <table className="op-table">
                  <thead>
                    <tr>
                      <th className="sticky-col-1">TT</th>
                      <th>Model</th>
                      <th>SKU</th>
                      <th>CT</th>
                      <th>Box/layer</th>
                      <th>Layer/PL</th>
                      <th className="is-calc-col">Box/PL</th>
                      <th className="is-calc-col">Q&apos;ty/pallet</th>
                      <th>Pallet size</th>
                      <th>Box size</th>
                      <th>Thùng trống</th>
                      <th>Sửa</th>
                    </tr>
                  </thead>
                  <tbody>
                    {visibleA1Rows.map((row, idx) => {
                      const boxPerPl =
                        (Number(row.boxPerLayer) || 0) * (Number(row.layerPerPallet) || 0);
                      const qtyPerPl = boxPerPl * (Number(row.ct) || 0);
                      const isJp = String(row.sku).toUpperCase().endsWith('-JP');
                      return (
                        <tr key={row.id}>
                          <td className="ctr sticky-col-1">
                            {(a1Page - 1) * PAGE_SIZE + idx + 1}
                          </td>
                          <td className="ctr">{row.model}</td>
                          <td className="mono">
                            {row.sku}{' '}
                            {isJp && <span className="op-badge op-badge-info">JP</span>}
                          </td>
                          <td className="ctr">{row.ct}</td>
                          <td className="ctr">{row.boxPerLayer}</td>
                          <td className="ctr">{row.layerPerPallet}</td>
                          <td className="ctr">{boxPerPl}</td>
                          <td className="num">
                            <strong>{fmtNum(qtyPerPl)}</strong>
                          </td>
                          <td>{row.palletSize || '-'}</td>
                          <td>{row.boxSize || '-'}</td>
                          <td>{row.emptyBoxDim || '-'}</td>
                          <td className="ctr">
                            <button
                              type="button"
                              className="op-row-btn"
                              title="Sửa SKU"
                              onClick={() => {
                                setA1Form({ ...EMPTY_A1_FORM, ...row });
                                setA1ModalOpen(true);
                              }}
                            >
                              <Pencil size={13} />
                            </button>
                            <button
                              type="button"
                              className="op-row-btn is-danger"
                              title="Xóa SKU"
                              onClick={() => store.deleteA1Row(row.id)}
                            >
                              <Trash2 size={13} />
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              <div className="op-pagination">
                <span>
                  Hiển thị {(a1Page - 1) * PAGE_SIZE + 1}–
                  {Math.min(a1Page * PAGE_SIZE, filteredA1Rows.length)} /{' '}
                  {fmtNum(filteredA1Rows.length)} SKU
                </span>
                <div className="op-page-btns">
                  <button
                    type="button"
                    className="btn btn-sm"
                    disabled={a1Page <= 1}
                    onClick={() => setA1Page((p) => Math.max(1, p - 1))}
                  >
                    Trước
                  </button>
                  <span>
                    Trang {a1Page}/{a1TotalPages}
                  </span>
                  <button
                    type="button"
                    className="btn btn-sm"
                    disabled={a1Page >= a1TotalPages}
                    onClick={() => setA1Page((p) => Math.min(a1TotalPages, p + 1))}
                  >
                    Sau
                  </button>
                </div>
              </div>
            </>
          )}
        </section>
      )}

      {/* ---------------- MODAL: PASTE FROM EXCEL ---------------- */}
      <Modal
        id="op-paste-modal"
        open={pasteModalOpen}
        title="Dán cột vàng từ Excel vào Plan ship"
        onClose={() => setPasteModalOpen(false)}
        footer={
          <>
            <button
              type="button"
              className="btn"
              onClick={() => setPasteModalOpen(false)}
            >
              Hủy
            </button>
            <button
              type="button"
              className="btn btn-primary"
              disabled={pastedPreviewRows.length === 0}
              onClick={handleConfirmPaste}
            >
              Nạp {pastedPreviewRows.length} dòng
            </button>
          </>
        }
      >
        <div className="op-form-field">
          <label className="op-form-label" htmlFor="op-paste-area">
            Copy từ Excel rồi nhấn Ctrl+V vào ô dưới đây
          </label>
          <span className="op-form-hint">
            Hỗ trợ <strong>có dòng tiêu đề</strong> (tự động nhận diện cột từ file Shipment
            DC) hoặc <strong>không có tiêu đề</strong> theo đúng thứ tự 8 cột vàng:{' '}
            <code>Ship date | Mã hàng | Q&apos;ty | DN | REMARK | Country | Fowarder | NCU/CU</code>
          </span>
          <textarea
            id="op-paste-area"
            className="op-form-textarea"
            placeholder={'2027-01-09\tGA11760-GB\t1420\t86831750\t\tNL\tDSV\tCU'}
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
          />
          <label className="op-checkbox-row" style={{ marginTop: 8 }}>
            <input
              type="checkbox"
              checked={pasteReplace}
              onChange={(e) => setPasteReplace(e.target.checked)}
            />
            Thay thế toàn bộ Plan ship hiện tại (bỏ chọn để nối thêm vào cuối)
          </label>
          {pastedPreviewRows.length > 0 && (
            <div className="op-preview-box">
              <span>
                Đọc được: <strong>{pastedPreviewRows.length} dòng</strong>
              </span>
              <span>
                Ví dụ đầu tiên: <code>{pastedPreviewRows[0].sku}</code> · SL{' '}
                <strong>{fmtNum(pastedPreviewRows[0].qty)}</strong> · DN{' '}
                <code>{pastedPreviewRows[0].dn || '-'}</code>
              </span>
            </div>
          )}
        </div>
      </Modal>

      {/* ---------------- MODAL: ADD / EDIT PLAN SHIP ROW ---------------- */}
      <Modal
        id="op-plan-modal"
        open={planModalOpen}
        title={planForm.id ? 'Chỉnh sửa dòng Plan ship' : 'Thêm dòng Plan ship'}
        onClose={() => setPlanModalOpen(false)}
        footer={
          <>
            <button
              type="button"
              className="btn"
              onClick={() => setPlanModalOpen(false)}
            >
              Hủy
            </button>
            <button
              type="submit"
              form="op-plan-form"
              className="btn btn-primary"
            >
              Lưu dòng
            </button>
          </>
        }
      >
        <form id="op-plan-form" className="op-form-grid" onSubmit={handleSavePlanForm}>
          <div className="op-form-field">
            <label className="op-form-label">Ship date</label>
            <input
              type="date"
              className="op-form-input"
              value={planForm.shipDate}
              onChange={(e) => setPlanForm((f) => ({ ...f, shipDate: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">DN</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="VD: 86831750"
              value={planForm.dn}
              onChange={(e) => setPlanForm((f) => ({ ...f, dn: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Mã hàng (SKU) *</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="VD: GA11760-GB"
              value={planForm.sku}
              onChange={(e) => setPlanForm((f) => ({ ...f, sku: e.target.value }))}
              required
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Q&apos;ty / số lượng *</label>
            <input
              type="number"
              className="op-form-input"
              min="0"
              placeholder="VD: 1420"
              value={planForm.qty}
              onChange={(e) => setPlanForm((f) => ({ ...f, qty: e.target.value }))}
              required
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Country (Thị trường)</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="US, CA, UK, NL, JP..."
              value={planForm.country}
              onChange={(e) => setPlanForm((f) => ({ ...f, country: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Forwarder</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="DGF, DSV, DHL Express..."
              value={planForm.forwarder}
              onChange={(e) => setPlanForm((f) => ({ ...f, forwarder: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">NCU / CU</label>
            <Select
              value={planForm.ncuCu || ''}
              options={[
                { value: 'CU', label: 'CU' },
                { value: 'NCU', label: 'NCU' },
                { value: '', label: '(Trống)' },
              ]}
              onChange={(val) => setPlanForm((f) => ({ ...f, ncuCu: val }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">REMARK</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="Batch / ghi chú..."
              value={planForm.remark}
              onChange={(e) => setPlanForm((f) => ({ ...f, remark: e.target.value }))}
            />
          </div>
        </form>
      </Modal>

      {/* ---------------- MODAL: ADD / EDIT MASTER A1 ---------------- */}
      <Modal
        id="op-a1-modal"
        open={a1ModalOpen}
        title={a1Form.id ? 'Chỉnh sửa Master A1' : 'Thêm SKU vào Master A1'}
        onClose={() => setA1ModalOpen(false)}
        footer={
          <>
            <button
              type="button"
              className="btn"
              onClick={() => setA1ModalOpen(false)}
            >
              Hủy
            </button>
            <button type="submit" form="op-a1-form" className="btn btn-primary">
              Lưu SKU
            </button>
          </>
        }
      >
        <form id="op-a1-form" className="op-form-grid" onSubmit={handleSaveA1Form}>
          <div className="op-form-field">
            <label className="op-form-label">Model</label>
            <input
              type="text"
              className="op-form-input"
              value={a1Form.model}
              onChange={(e) => setA1Form((f) => ({ ...f, model: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">SKU * (JP thêm đuôi -JP)</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="VD: GA11760-GB hoặc GA11760-CA-JP"
              value={a1Form.sku}
              onChange={(e) => setA1Form((f) => ({ ...f, sku: e.target.value }))}
              required
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">CT (pcs / hộp)</label>
            <input
              type="number"
              className="op-form-input"
              value={a1Form.ct}
              onChange={(e) => setA1Form((f) => ({ ...f, ct: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Box / layer</label>
            <input
              type="number"
              className="op-form-input"
              value={a1Form.boxPerLayer}
              onChange={(e) => setA1Form((f) => ({ ...f, boxPerLayer: e.target.value }))}
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Layer / pallet</label>
            <input
              type="number"
              className="op-form-input"
              value={a1Form.layerPerPallet}
              onChange={(e) =>
                setA1Form((f) => ({ ...f, layerPerPallet: e.target.value }))
              }
            />
          </div>
          <div className="op-form-field">
            <label className="op-form-label">Pallet size</label>
            <input
              type="text"
              className="op-form-input"
              placeholder="Pallet gỗ 1200x1000 / pallet nhựa 1100*1100"
              value={a1Form.palletSize}
              onChange={(e) => setA1Form((f) => ({ ...f, palletSize: e.target.value }))}
            />
          </div>
          <div className="op-form-field full">
            <div className="op-preview-box">
              <span>
                Box/PL:{' '}
                <strong>
                  {(Number(a1Form.boxPerLayer) || 0) * (Number(a1Form.layerPerPallet) || 0)}
                </strong>
              </span>
              <span>
                Q&apos;ty/pallet:{' '}
                <strong>
                  {fmtNum(
                    (Number(a1Form.boxPerLayer) || 0) *
                      (Number(a1Form.layerPerPallet) || 0) *
                      (Number(a1Form.ct) || 0),
                  )}
                </strong>
              </span>
            </div>
          </div>
        </form>
      </Modal>

      {/* ---------------- MODAL: EXPORT EXCEL ---------------- */}
      <Modal
        id="op-export-modal"
        open={exportModalOpen}
        title="Xuất file Excel Order Packing"
        onClose={() => setExportModalOpen(false)}
        footer={
          <>
            <button
              type="button"
              className="btn"
              onClick={() => setExportModalOpen(false)}
            >
              Hủy
            </button>
            <button
              type="button"
              className="btn btn-primary"
              disabled={
                !exportSheets.a1 &&
                !exportSheets.planShip &&
                !exportSheets.checkSheet &&
                !exportSheets.summary
              }
              onClick={handleConfirmExport}
            >
              <Download size={14} />
              Tải xuống .xlsx
            </button>
          </>
        }
      >
        <div className="op-export-list">
          <label className="op-export-item">
            <input
              type="checkbox"
              checked={exportSheets.checkSheet}
              onChange={(e) =>
                setExportSheets((s) => ({ ...s, checkSheet: e.target.checked }))
              }
            />
            <div>
              <strong>Check sheet PK</strong> ({fmtNum(store.checkSheetRows.length)} dòng pallet)
              <div className="op-form-hint">
                Đầy đủ 36 cột A:AJ, công thức tính hộp thực tế &amp; dữ liệu check kho V/X
              </div>
            </div>
          </label>

          <label className="op-export-item">
            <input
              type="checkbox"
              checked={exportSheets.planShip}
              onChange={(e) =>
                setExportSheets((s) => ({ ...s, planShip: e.target.checked }))
              }
            />
            <div>
              <strong>Plan ship</strong> ({fmtNum(store.planRows.length)} dòng DN)
              <div className="op-form-hint">
                Cột vàng bôi màu gốc + toàn bộ công thức VLOOKUP/INDEX từ sheet A1
              </div>
            </div>
          </label>

          <label className="op-export-item">
            <input
              type="checkbox"
              checked={exportSheets.summary}
              onChange={(e) =>
                setExportSheets((s) => ({ ...s, summary: e.target.checked }))
              }
            />
            <div>
              <strong>Sheet4 (Tổng hợp ma trận)</strong> ({store.summaryMatrix.rows.length} SKU ×{' '}
              {store.summaryMatrix.dates.length} ngày)
              <div className="op-form-hint">
                Công thức SUMIFS &amp; tổng hàng/cột
              </div>
            </div>
          </label>

          <label className="op-export-item">
            <input
              type="checkbox"
              checked={exportSheets.a1}
              onChange={(e) =>
                setExportSheets((s) => ({ ...s, a1: e.target.checked }))
              }
            />
            <div>
              <strong>A1 (Master quy cách đóng gói)</strong> ({fmtNum(store.a1Rows.length)} SKU)
              <div className="op-form-hint">
                Bảng quy cách CT, Box/layer, Layer/pallet, Pallet size (gồm -JP)
              </div>
            </div>
          </label>
        </div>
      </Modal>

          <DcShipmentImportModal
        open={dcModalOpen}
        onClose={() => setDcModalOpen(false)}
        a1Rows={store.a1Rows}
        existingPlanRows={store.planRows}
        isLiveDb={store.isLiveDb}
        isAppending={store.isAppending}
        onCommit={store.appendFromDcShipment}
        showToast={showToast}
      />

      {/* ---------------- MODAL: GOOGLE SHEETS SYNC ---------------- */}
      <Modal
        id="op-gs-modal"
        open={gsModalOpen}
        title="Đồng bộ Google Sheets (A1 & Plan ship)"
        onClose={() => setGsModalOpen(false)}
        footer={
          <>
            {store.isLiveDb && (
              <button
                type="button"
                className="btn"
                style={{ marginRight: 'auto' }}
                onClick={() => {
                  if (
                    window.confirm(
                      'Ngắt kết nối Google Sheets Live DB và chuyển về chế độ Offline Excel?',
                    )
                  ) {
                    store.disconnectDb();
                    setGsModalOpen(false);
                  }
                }}
              >
                Ngắt kết nối DB
              </button>
            )}
            <button
              type="button"
              className="btn"
              disabled={gsTesting || store.isSyncing}
              onClick={handleTestGs}
            >
              {gsTesting ? <Loader2 size={14} className="op-spin" /> : <CheckCircle2 size={14} />}
              Kiểm tra kết nối
            </button>
            <button
              type="button"
              className="btn"
              onClick={() => {
                store.saveSyncConfig(gsForm);
                showToast?.('Đã lưu cấu hình kết nối DB.');
              }}
            >
              Lưu cấu hình
            </button>
            <button
              type="button"
              className="btn btn-primary"
              disabled={store.isSyncing || (!gsWantA1 && !gsWantPlan)}
              onClick={handleSyncGs}
            >
              <RefreshCw size={14} className={store.isSyncing ? 'op-spin' : ''} />
              Kết nối &amp; Tải ngay
            </button>
          </>
        }
      >
        {(gsStatus || store.syncConfig?.lastSyncedAt) && (
          <div
            className={`op-sync-status${
              gsStatus?.type === 'ok'
                ? ' is-ok'
                : gsStatus?.type === 'err'
                  ? ' is-err'
                  : ''
            }`}
          >
            <span>
              {gsStatus
                ? gsStatus.text
                : `Lần đồng bộ gần nhất: ${formatSyncedAt(store.syncConfig.lastSyncedAt)}${
                    store.syncConfig.spreadsheetName
                      ? ` · File: ${store.syncConfig.spreadsheetName}`
                      : ''
                  }`}
            </span>
          </div>
        )}

        <div className="op-form-grid">
          <div className="op-form-field full">
            <label className="op-form-label" htmlFor="op-gs-url">
              Web App URL (Apps Script) *
            </label>
            <input
              id="op-gs-url"
              type="url"
              className="op-form-input"
              placeholder="https://script.google.com/macros/s/.../exec"
              value={gsForm.webAppUrl}
              onChange={(e) => setGsForm((f) => ({ ...f, webAppUrl: e.target.value }))}
            />
          </div>

          <div className="op-form-field full">
            <label className="op-form-label" htmlFor="op-gs-key">
              API Key (tùy chọn — nếu có đặt trong Script Properties)
            </label>
            <input
              id="op-gs-key"
              type="password"
              className="op-form-input"
              placeholder="Để trống nếu không đặt API_KEY"
              value={gsForm.apiKey}
              onChange={(e) => setGsForm((f) => ({ ...f, apiKey: e.target.value }))}
            />
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-gs-a1">
              Tên sheet Master A1
            </label>
            <input
              id="op-gs-a1"
              type="text"
              className="op-form-input"
              value={gsForm.a1SheetName}
              onChange={(e) =>
                setGsForm((f) => ({ ...f, a1SheetName: e.target.value }))
              }
            />
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-gs-plan">
              Tên sheet Plan ship
            </label>
            <input
              id="op-gs-plan"
              type="text"
              className="op-form-input"
              value={gsForm.planSheetName}
              onChange={(e) =>
                setGsForm((f) => ({ ...f, planSheetName: e.target.value }))
              }
            />
          </div>
        </div>

        <div className="op-sync-options">
          <div className="op-form-hint" style={{ marginBottom: 2 }}>
            Khi đã kết nối Live DB: app <strong>chỉ lưu URL/cấu hình kết nối</strong>, dữ
            liệu <code>A1</code> và <code>Plan ship</code> luôn được đọc trực tiếp từ Google
            Sheets (không cache vào <code>localStorage</code>).
          </div>
          <div className="op-form-grid">
            <div className="op-form-field">
              <label className="op-form-label">Tự động làm mới (Auto-refresh)</label>
              <Select
                size="compact"
                value={String(gsForm.autoRefreshSec ?? 60)}
                options={[
                  { value: '0', label: 'Tắt (chỉ tải khi mở / bấm Làm mới)' },
                  { value: '30', label: 'Mỗi 30 giây' },
                  { value: '60', label: 'Mỗi 1 phút' },
                  { value: '120', label: 'Mỗi 2 phút' },
                  { value: '300', label: 'Mỗi 5 phút' },
                ]}
                onChange={(val) =>
                  setGsForm((f) => ({ ...f, autoRefreshSec: Number(val) || 0 }))
                }
              />
            </div>
            <div className="op-form-field" style={{ justifyContent: 'flex-end' }}>
              <label className="op-checkbox-row" style={{ paddingBottom: 6 }}>
                <input
                  type="checkbox"
                  checked={Boolean(gsForm.refreshOnFocus)}
                  onChange={(e) =>
                    setGsForm((f) => ({ ...f, refreshOnFocus: e.target.checked }))
                  }
                />
                Tự làm mới khi quay lại tab này
              </label>
            </div>
          </div>

          <label className="op-checkbox-row">
            <input
              type="checkbox"
              checked={gsWantA1}
              onChange={(e) => setGsWantA1(e.target.checked)}
            />
            Nạp sheet <strong>{gsForm.a1SheetName || 'A1'}</strong> (Master quy cách đóng gói)
          </label>
          <label className="op-checkbox-row">
            <input
              type="checkbox"
              checked={gsWantPlan}
              onChange={(e) => setGsWantPlan(e.target.checked)}
            />
            Nạp sheet <strong>{gsForm.planSheetName || 'Plan ship'}</strong> (các cột vàng)
          </label>
          {gsWantPlan && (
            <div className="op-form-grid" style={{ marginTop: 4 }}>
              <div className="op-form-field">
                <label className="op-form-label">Chế độ nạp Plan ship</label>
                <Select
                  size="compact"
                  value={gsPlanMode}
                  options={[
                    { value: 'replace', label: 'Thay thế Plan ship hiện tại' },
                    { value: 'append', label: 'Nối thêm vào cuối' },
                  ]}
                  onChange={setGsPlanMode}
                />
              </div>
              <div className="op-form-field" style={{ justifyContent: 'flex-end' }}>
                <label className="op-checkbox-row" style={{ paddingBottom: 6 }}>
                  <input
                    type="checkbox"
                    checked={gsKeepOverrides}
                    onChange={(e) => setGsKeepOverrides(e.target.checked)}
                  />
                  Giữ dữ liệu check kho (S:AJ)
                </label>
              </div>
            </div>
          )}
        </div>

        <details className="op-sync-guide">
          <summary>Hướng dẫn cài đặt Apps Script (chỉ làm 1 lần ~2 phút)</summary>
          <div className="op-sync-guide-body">
            <ol>
              <li>
                Mở file Google Sheets <strong>Order Packing</strong> của bạn →{' '}
                <code>Extensions → Apps Script</code>.
              </li>
              <li>
                Mở file <code>apps-script/OrderPacking.gs</code> trong dự án, copy toàn bộ
                nội dung dán vào <code>Code.gs</code> rồi lưu (<code>Ctrl+S</code>).
              </li>
              <li>
                <em>(Khuyến nghị)</em> Vào <code>Project Settings → Script Properties</code>,
                thêm <code>API_KEY</code> bất kỳ để bảo mật.
              </li>
              <li>
                Nhấn <code>Deploy → New deployment → Web app</code>, chọn{' '}
                <code>Execute as: Me</code> và <code>Who has access: Anyone</code>.
              </li>
              <li>
                Copy <strong>Web App URL</strong> dán vào ô phía trên và bấm{' '}
                <strong>Kiểm tra kết nối</strong>.
              </li>
            </ol>
          </div>
        </details>
      </Modal>
    </div>
  );
}
