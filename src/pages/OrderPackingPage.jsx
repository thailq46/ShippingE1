import {
  AlertTriangle,
  CheckCircle2,
  Copy,
  Database,
  Download,
  FileSpreadsheet,
  FolderKanban,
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
  X,
} from 'lucide-react';
import { useEffect, useMemo, useRef, useState } from 'react';
import { useConfirm } from '../components/common/ConfirmDialog';
import { Modal } from '../components/common/Modal';
import { Select } from '../components/common/Select';
import { DcShipmentImportModal } from '../components/order-packing/DcShipmentImportModal';
import { ModelManagerModal } from '../components/order-packing/ModelManagerModal';
import {
  buildA1Map,
  buildMultiPalletColorMap,
  buildMultiPalletGroupKey,
  buildPlanEditChangeParts,
  computePlanShipRow,
  formatDisplayDate,
  formatShortDate,
  mergeRemarkForEdit,
  splitQtyIntoPallets,
  trimCollapseText,
  validateAndNormalizeA1Input,
  validateAndNormalizePlanRowInput,
} from '../services/orderPacking';
import {
  buildPkCopyPayload,
  getPkSelectionState,
  toggleAllPkSelection,
  writeRichTableToClipboard,
} from '../utils/pkCopyHelpers';
import {
  formatModelBadgeLabel,
  groupModelsByProject,
} from '../utils/modelRegistryHelpers';

const PAGE_SIZE = 80;

const fmtNum = (n) => Number(n || 0).toLocaleString('en-US');

function getPaginationItems(current, total) {
  if (total <= 7) {
    return Array.from({ length: total }, (_, i) => i + 1);
  }
  if (current <= 5) {
    return [1, 2, 3, 4, 5, 6, '...', total];
  }
  if (current >= total - 4) {
    return [
      1,
      '...',
      total - 5,
      total - 4,
      total - 3,
      total - 2,
      total - 1,
      total,
    ];
  }
  return [1, '...', current - 1, current, current + 1, '...', total];
}

function PaginationBar({ page, totalPages, totalItems, unit, onChange }) {
  const safeTotal = Math.max(1, totalPages);
  const start = totalItems > 0 ? (page - 1) * PAGE_SIZE + 1 : 0;
  const end = Math.min(page * PAGE_SIZE, totalItems);
  const items = getPaginationItems(page, safeTotal);

  return (
    <div className="op-pagination">
      <span>
        Hiển thị {start}–{end} / {fmtNum(totalItems)} {unit}
      </span>
      <div className="op-page-btns" role="navigation" aria-label="Phân trang">
        <button
          type="button"
          className="btn btn-sm"
          disabled={page <= 1}
          onClick={() => onChange(Math.max(1, page - 1))}
        >
          Trước
        </button>
        {items.map((item, idx) =>
          item === '...' ? (
            <span key={`dots-${idx}`} className="op-page-dots" aria-hidden="true">
              …
            </span>
          ) : (
            <button
              key={item}
              type="button"
              className={`op-page-num${item === page ? ' is-active' : ''}`}
              aria-current={item === page ? 'page' : undefined}
              onClick={() => onChange(item)}
            >
              {item}
            </button>
          ),
        )}
        <button
          type="button"
          className="btn btn-sm"
          disabled={page >= safeTotal}
          onClick={() => onChange(Math.min(safeTotal, page + 1))}
        >
          Sau
        </button>
      </div>
    </div>
  );
}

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

const SKELETON_ROW_WIDTHS = [
  ['52%', '74%', '66%', '88%', '56%', '72%', '62%', '70%'],
  ['52%', '62%', '82%', '76%', '64%', '68%', '74%', '54%'],
  ['52%', '80%', '70%', '92%', '52%', '78%', '58%', '66%'],
  ['52%', '68%', '74%', '84%', '60%', '62%', '78%', '58%'],
  ['52%', '76%', '64%', '90%', '54%', '74%', '66%', '72%'],
  ['52%', '60%', '80%', '78%', '62%', '70%', '72%', '50%'],
  ['52%', '72%', '68%', '86%', '58%', '76%', '60%', '68%'],
  ['52%', '66%', '76%', '82%', '56%', '64%', '70%', '60%'],
];

function TableLoadingSkeleton({ title, subtitle, rows = 7, compact = false }) {
  return (
    <div
      className={`op-table-skeleton${compact ? ' is-compact' : ''}`}
      role="status"
      aria-live="polite"
      aria-busy="true"
    >
      <div className="op-table-skeleton-bar" aria-hidden="true" />
      <div className="op-table-skeleton-status">
        <span className="op-table-skeleton-status-icon" aria-hidden="true">
          <RefreshCw size={14} className="op-spin" />
        </span>
        <div className="op-table-skeleton-status-text">
          <strong>{title}</strong>
          <span>{subtitle}</span>
        </div>
      </div>
      <div className="op-table-skeleton-grid" aria-hidden="true">
        <div className="op-table-skeleton-row is-head">
          {['48%', '68%', '60%', '74%', '52%', '64%', '56%', '62%'].map((w, i) => (
            <span key={i} className="op-skeleton-bone" style={{ width: w }} />
          ))}
        </div>
        {SKELETON_ROW_WIDTHS.slice(0, rows).map((widths, rIdx) => (
          <div key={rIdx} className="op-table-skeleton-row">
            {widths.map((w, cIdx) => (
              <span
                key={cIdx}
                className="op-skeleton-bone"
                style={{ width: w, animationDelay: `${(rIdx * 60 + cIdx * 20) % 420}ms` }}
              />
            ))}
          </div>
        ))}
      </div>
    </div>
  );
}

export function OrderPackingPage({
  store,
  auth,
  activeTab: controlledTab,
  onTabChange,
  onOpenLogin,
  showToast,
}) {
  const confirm = useConfirm();
  const canEdit = Boolean(store.canEdit);
  const [internalTab, setInternalTab] = useState('plan'); // 'plan' | 'pk' | 'summary' | 'a1'
  const activeTab = controlledTab ?? internalTab;
  const setActiveTab = (nextTab) => {
    setInternalTab(nextTab);
    onTabChange?.(nextTab);
  };

  // Filters
  const [searchQuery, setSearchQuery] = useState('');
  const [weekFilter, setWeekFilter] = useState('ALL');
  const [dateFilter, setDateFilter] = useState('ALL');
  const [fwdFilter, setFwdFilter] = useState('ALL');
  const [countryFilter, setCountryFilter] = useState('ALL');
  const [typeFilter, setTypeFilter] = useState('ALL');
  const [layerFilter, setLayerFilter] = useState('ALL');
  const [a1Search, setA1Search] = useState('');

  // Pagination
  const [planPage, setPlanPage] = useState(1);
  const [pkPage, setPkPage] = useState(1);
  const [a1Page, setA1Page] = useState(1);

  // Modals
  const [planModalOpen, setPlanModalOpen] = useState(false);
  const [planForm, setPlanForm] = useState(EMPTY_PLAN_FORM);
  const [planEditOriginal, setPlanEditOriginal] = useState(null);
  const [planFormErrors, setPlanFormErrors] = useState({});
  const [planFormSubmitting, setPlanFormSubmitting] = useState(false);
  const submittingPlanRef = useRef(false);
  const [planScrolledX, setPlanScrolledX] = useState(false);
  const [pkScrolledX, setPkScrolledX] = useState(false);

  // Check sheet PK copy mode (select rows -> copy from "Ngày" rightwards with pallet colors)
  const [pkCopyMode, setPkCopyMode] = useState(false);
  const [pkSelectedIds, setPkSelectedIds] = useState(() => new Set());
  const [pkCopying, setPkCopying] = useState(false);
  const pkSelectAllRef = useRef(null);

  const [a1ModalOpen, setA1ModalOpen] = useState(false);
  const [a1Form, setA1Form] = useState(EMPTY_A1_FORM);
  const [a1EditOriginal, setA1EditOriginal] = useState(null);
  const [a1FormErrors, setA1FormErrors] = useState({});
  const [a1FormSubmitting, setA1FormSubmitting] = useState(false);
  const [a1ShowExtraDims, setA1ShowExtraDims] = useState(false);
  const submittingA1Ref = useRef(false);

  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [exportSheets, setExportSheets] = useState({
    a1: true,
    planShip: true,
    checkSheet: true,
    summary: true,
  });

  // DC Shipment -> Order Packing modal
  const [dcModalOpen, setDcModalOpen] = useState(false);

  // Multi-Project / Multi-Model manager modal
  const [modelModalOpen, setModelModalOpen] = useState(false);

  const modelGroups = useMemo(
    () => groupModelsByProject(store.models || [], { includeArchived: false }),
    [store.models],
  );
  const activeProject = store.activeModel?.project || modelGroups.projects[0] || 'P26';
  const activeProjectModels = modelGroups.byProject[activeProject] || [];

  const handleSwitchModelClean = async (nextKey, explicitModel = null) => {
    setSearchQuery('');
    setWeekFilter('ALL');
    setDateFilter('ALL');
    setFwdFilter('ALL');
    setCountryFilter('ALL');
    setTypeFilter('ALL');
    setLayerFilter('ALL');
    setA1Search('');
    setPlanPage(1);
    setPkPage(1);
    setA1Page(1);
    setPkCopyMode(false);
    setPkSelectedIds(new Set());
    setPlanModalOpen(false);
    setA1ModalOpen(false);
    await store.switchModel?.(nextKey, explicitModel);
  };

  // Google Sheets sync modal
  const [gsModalOpen, setGsModalOpen] = useState(false);
  const [gsForm, setGsForm] = useState({
    webAppUrl: store.syncConfig?.webAppUrl || '',
    apiKey: store.syncConfig?.apiKey || '',
    a1SheetName: store.syncConfig?.a1SheetName || 'A1',
    planSheetName: store.syncConfig?.planSheetName || 'Plan ship',
  });
  const [gsWantA1, setGsWantA1] = useState(true);
  const [gsWantPlan, setGsWantPlan] = useState(true);
  const [gsPlanMode, setGsPlanMode] = useState('replace');
  const [gsTesting, setGsTesting] = useState(false);
  const [gsStatus, setGsStatus] = useState(null); // { type: 'ok'|'err', text: string }

  const openGsModal = () => {
    setGsForm({
      webAppUrl: store.syncConfig?.webAppUrl || '',
      apiKey: store.syncConfig?.apiKey || '',
      a1SheetName: store.syncConfig?.a1SheetName || 'A1',
      planSheetName: store.syncConfig?.planSheetName || 'Plan ship',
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

  const pkSelection = useMemo(
    () => getPkSelectionState(pkSelectedIds, filteredPkRows),
    [pkSelectedIds, filteredPkRows],
  );

  useEffect(() => {
    if (pkSelectAllRef.current) {
      pkSelectAllRef.current.indeterminate = pkCopyMode && pkSelection.someSelected;
    }
  }, [pkCopyMode, pkSelection.someSelected]);

  const handleTogglePkCopyMode = () => {
    setPkCopyMode((prev) => {
      if (prev) setPkSelectedIds(new Set());
      return !prev;
    });
  };

  const handleTogglePkRow = (rowId) => {
    setPkSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(rowId)) next.delete(rowId);
      else next.add(rowId);
      return next;
    });
  };

  const handleToggleAllPk = () => {
    setPkSelectedIds((prev) => toggleAllPkSelection(prev, filteredPkRows));
  };

  const handleCopySelectedPkRows = async () => {
    if (pkCopying) return;
    if (pkSelection.selectedCount === 0) {
      showToast?.('Vui lòng tick chọn ít nhất 1 dòng để copy.');
      return;
    }
    setPkCopying(true);
    try {
      const payload = buildPkCopyPayload(pkSelection.selectedRows, pkGroupColorMap);
      await writeRichTableToClipboard(payload);
      showToast?.(
        `Đã copy ${payload.rowCount} dòng (từ cột Ngày → Tổng hộp, giữ nguyên màu chia pallet). Hãy Ctrl+V vào file Order packing.`,
      );
    } catch (err) {
      showToast?.(`Lỗi copy: ${err?.message || err}`);
    } finally {
      setPkCopying(false);
    }
  };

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

  const a1Map = useMemo(() => buildA1Map(store.a1Rows), [store.a1Rows]);

  const existingDnSet = useMemo(() => {
    const set = new Set();
    for (const r of store.planRows) {
      const dn = trimCollapseText(r.dn);
      if (dn) set.add(dn);
    }
    return set;
  }, [store.planRows]);

  const planFormPreview = useMemo(() => {
    if (!planModalOpen) return null;
    let prevRow = planForm.id
      ? store.planRows.find((r) => r.id === planForm.id) || null
      : null;
    if (!prevRow && planForm.id && planEditOriginal) {
      prevRow = planEditOriginal;
    }
    const currentDn = prevRow?.dn || '';
    const check = validateAndNormalizePlanRowInput(planForm, {
      existingDnSet,
      currentDn,
    });
    const computed =
      check.value.sku && check.value.qty > 0
        ? computePlanShipRow(check.value, a1Map)
        : null;
    const parts = computed
      ? splitQtyIntoPallets(computed.qty, computed.qtyPerFullPL)
      : [];
    const changeParts = prevRow ? buildPlanEditChangeParts(prevRow, check.value) : [];
    const mergedRemarkPreview = prevRow
      ? mergeRemarkForEdit(prevRow.remark, check.value.remark, changeParts)
      : '';
    return { check, computed, parts, prevRow, changeParts, mergedRemarkPreview };
  }, [planModalOpen, planForm, planEditOriginal, store.planRows, existingDnSet, a1Map]);

  const resetPlanFieldError = (field) => {
    setPlanFormErrors((prev) => {
      if (!prev[field]) return prev;
      const next = { ...prev };
      delete next[field];
      return next;
    });
  };

  const openNewPlanModal = () => {
    setPlanForm(EMPTY_PLAN_FORM);
    setPlanEditOriginal(null);
    setPlanFormErrors({});
    setPlanModalOpen(true);
  };

  const closePlanModal = () => {
    if (planFormSubmitting || store.isAppending) return;
    setPlanModalOpen(false);
    setPlanEditOriginal(null);
    setPlanFormErrors({});
  };

  // Plan row submit (trim 2 đầu + validate toàn diện + ghi thẳng vào đúng dòng Google Sheets)
  const handleSavePlanForm = async (e) => {
    e.preventDefault();
    if (submittingPlanRef.current || store.isAppending) return;

    const prevRow = planForm.id
      ? store.planRows.find((r) => r.id === planForm.id) || planEditOriginal
      : null;
    const currentDn = prevRow?.dn || '';
    const res = validateAndNormalizePlanRowInput(planForm, {
      existingDnSet,
      currentDn,
    });

    // Cập nhật lại giá trị đã trim lên form để người dùng thấy rõ
    setPlanForm({
      ...res.value,
      qty: res.ok ? String(res.value.qty) : planForm.qty,
    });

    if (!res.ok) {
      setPlanFormErrors(res.errors);
      const firstErr = Object.values(res.errors)[0];
      showToast?.(firstErr || 'Vui lòng kiểm tra lại thông tin dòng Plan ship.');
      return;
    }

    setPlanFormErrors({});
    submittingPlanRef.current = true;
    setPlanFormSubmitting(true);
    try {
      const formatConflictDiffs = (conflict) => {
        const diffs = Array.isArray(conflict?.diffs) ? conflict.diffs : [];
        if (diffs.length === 0) {
          return 'Dữ liệu dòng này trên Google Sheets đã thay đổi sau khi bạn mở hộp thoại sửa.';
        }
        return diffs
          .map(
            (d) =>
              `• ${d.label}: "${d.expected === '' ? '(trống)' : d.expected}" → "${d.actual === '' ? '(trống)' : d.actual}"`,
          )
          .join('\n');
      };

      let saveResult = await store.addOrUpdatePlanRow(res.value, planEditOriginal);
      if (saveResult && typeof saveResult === 'object' && saveResult.conflict) {
        const overwrite = await confirm({
          title: 'Dữ liệu Plan ship vừa bị người khác sửa',
          message: `Dòng ${saveResult.conflict.rowNumber || ''} trên Google Sheets đã thay đổi sau khi bạn mở hộp thoại chỉnh sửa.`,
          description: formatConflictDiffs(saveResult.conflict),
          variant: 'warning',
          confirmText: 'Vẫn ghi đè',
          cancelText: 'Tải lại dữ liệu mới',
        });
        if (overwrite) {
          saveResult = await store.addOrUpdatePlanRow(res.value, planEditOriginal, {
            forceOverwrite: true,
          });
        } else {
          setPlanModalOpen(false);
          setPlanForm(EMPTY_PLAN_FORM);
          setPlanEditOriginal(null);
          setPlanFormErrors({});
          await store.syncFromGoogleSheets({
            silent: false,
            wantA1: false,
            wantPlan: true,
            planMode: 'replace',
          });
          return;
        }
      }
      if (saveResult === true) {
        setPlanModalOpen(false);
        setPlanForm(EMPTY_PLAN_FORM);
        setPlanEditOriginal(null);
        setPlanFormErrors({});
      }
    } finally {
      submittingPlanRef.current = false;
      setPlanFormSubmitting(false);
    }
  };

  const existingA1SkuSet = useMemo(() => {
    const set = new Set();
    for (const r of store.a1Rows) {
      const sku = trimCollapseText(r.sku).toUpperCase();
      if (sku) set.add(sku);
    }
    return set;
  }, [store.a1Rows]);

  const resetA1FieldError = (field) => {
    setA1FormErrors((prev) => {
      if (!prev[field]) return prev;
      const next = { ...prev };
      delete next[field];
      return next;
    });
  };

  const openNewA1Modal = () => {
    setA1Form(EMPTY_A1_FORM);
    setA1EditOriginal(null);
    setA1FormErrors({});
    setA1ShowExtraDims(false);
    setA1ModalOpen(true);
  };

  const closeA1Modal = () => {
    if (a1FormSubmitting || store.isSavingA1) return;
    setA1ModalOpen(false);
    setA1EditOriginal(null);
    setA1FormErrors({});
  };

  // A1 row submit (Admin only + validate toàn diện + lưu thẳng Google Sheets)
  const handleSaveA1Form = async (e) => {
    e.preventDefault();
    if (submittingA1Ref.current || store.isSavingA1) return;

    const prevRow = a1Form.id
      ? store.a1Rows.find((r) => r.id === a1Form.id) || a1EditOriginal
      : null;
    const res = validateAndNormalizeA1Input(a1Form, {
      existingSkuSet: existingA1SkuSet,
      currentSku: prevRow?.sku || '',
    });

    setA1Form((f) => ({
      ...f,
      ...res.value,
      ct: res.ok ? String(res.value.ct) : f.ct,
      boxPerLayer: res.ok ? String(res.value.boxPerLayer) : f.boxPerLayer,
      layerPerPallet: res.ok ? String(res.value.layerPerPallet) : f.layerPerPallet,
    }));

    if (!res.ok) {
      setA1FormErrors(res.errors);
      const firstErr = Object.values(res.errors)[0];
      showToast?.(firstErr || 'Vui lòng kiểm tra lại thông tin SKU Master A1.');
      return;
    }

    setA1FormErrors({});
    submittingA1Ref.current = true;
    setA1FormSubmitting(true);
    try {
      let saveResult = await store.upsertA1Row(res.value, a1EditOriginal);
      if (saveResult && typeof saveResult === 'object' && saveResult.conflict) {
        const diffs = Array.isArray(saveResult.conflict?.diffs)
          ? saveResult.conflict.diffs
          : [];
        const diffDesc = diffs.length
          ? diffs
              .map(
                (d) =>
                  `• ${d.label}: "${d.expected === '' ? '(trống)' : d.expected}" → "${d.actual === '' ? '(trống)' : d.actual}"`,
              )
              .join('\n')
          : 'SKU này trên sheet A1 đã thay đổi sau khi bạn mở hộp thoại sửa.';
        const overwrite = await confirm({
          title: 'Dữ liệu Master A1 vừa bị người khác sửa',
          message: `Dòng ${saveResult.conflict.rowNumber || ''} trên sheet A1 đã thay đổi sau khi bạn mở hộp thoại chỉnh sửa.`,
          description: diffDesc,
          variant: 'warning',
          confirmText: 'Vẫn ghi đè',
          cancelText: 'Tải lại dữ liệu mới',
        });
        if (overwrite) {
          saveResult = await store.upsertA1Row(res.value, a1EditOriginal, {
            forceOverwrite: true,
          });
        } else {
          setA1ModalOpen(false);
          setA1Form(EMPTY_A1_FORM);
          setA1EditOriginal(null);
          setA1FormErrors({});
          await store.syncFromGoogleSheets({
            silent: false,
            wantA1: true,
            wantPlan: false,
          });
          return;
        }
      }
      if (saveResult === true) {
        setA1ModalOpen(false);
        setA1Form(EMPTY_A1_FORM);
        setA1EditOriginal(null);
        setA1FormErrors({});
      }
    } finally {
      submittingA1Ref.current = false;
      setA1FormSubmitting(false);
    }
  };

  const handleDeleteA1Row = async (row) => {
    if (!canEdit || store.isSavingA1) return;
    const skuKey = trimCollapseText(row.sku).toUpperCase();
    const usedCount = store.planRows.filter((p) => {
      const key = trimCollapseText(p.keySku || p.sku).toUpperCase();
      return key === skuKey || trimCollapseText(p.sku).toUpperCase() === skuKey;
    }).length;
    const ok = await confirm({
      title: 'Xóa SKU khỏi Master A1',
      message: `Xóa SKU "${row.sku}" khỏi Master A1${store.isLiveDb ? ' trên Google Sheets' : ''}?`,
      description:
        usedCount > 0
          ? `Cảnh báo: SKU này đang được sử dụng bởi ${usedCount} dòng trong Plan ship. Nếu xóa, các dòng đó sẽ báo "Thiếu Master A1".`
          : '',
      variant: 'danger',
      confirmText: 'Xóa SKU',
      cancelText: 'Hủy',
    });
    if (!ok) return;
    await store.deleteA1Row(row);
  };

  const handleConfirmExport = async () => {
    setExportModalOpen(false);
    await store.exportExcel(exportSheets);
  };

  return (
    <div className="op-page">
      {/* Hero Header */}
      <section className="op-hero-card">
        <div className="op-hero-left">
          <div className="op-hero-title-row">
            <h2 className="op-hero-title">Order Packing &amp; Chia Pallet</h2>
            {modelGroups.projects.length > 0 ? (
              <div className="op-model-switcher">
                <div
                  className="op-model-switcher-pill"
                  role="group"
                  aria-label="Chọn dự án và Model"
                >
                  <Select
                    size="pill"
                    className="op-model-select-trigger is-project"
                    ariaLabel="Chọn dự án"
                    menuMinWidth={142}
                    searchable={modelGroups.projects.length >= 8}
                    value={activeProject}
                    options={modelGroups.projects.map((p) => ({
                      value: p,
                      label: p,
                      badge: `${(modelGroups.byProject[p] || []).length}`,
                    }))}
                    onChange={(nextProj) => {
                      const first = (modelGroups.byProject[nextProj] || [])[0];
                      if (first) handleSwitchModelClean(first.modelKey, first);
                    }}
                  />
                  <span className="op-model-switcher-divider" aria-hidden="true" />
                  <Select
                    size="pill"
                    className="op-model-select-trigger is-model"
                    ariaLabel="Chọn Model"
                    menuMinWidth={172}
                    searchable={activeProjectModels.length >= 8}
                    value={store.activeModelKey || ''}
                    options={activeProjectModels.map((m) => ({
                      value: m.modelKey,
                      label: m.modelName,
                      dot: m.color || '#6366f1',
                    }))}
                    onChange={(nextKey) => handleSwitchModelClean(nextKey)}
                  />
                </div>
                {canEdit && (
                  <button
                    type="button"
                    className="btn btn-sm op-model-manage-btn"
                    title="Thêm / Sửa / Lưu trữ Dự án & Model"
                    onClick={() => setModelModalOpen(true)}
                  >
                    <FolderKanban size={13} />
                    Quản lý Model
                  </button>
                )}
              </div>
            ) : (
              <span
                className="op-model-active-badge"
                style={{
                  borderColor: store.activeModel?.color || '#6366f1',
                  color: store.activeModel?.color || '#6366f1',
                }}
                title="Dự án · Model đang mở"
              >
                <span
                  className="op-model-dot"
                  style={{ backgroundColor: store.activeModel?.color || '#6366f1' }}
                />
                {formatModelBadgeLabel(store.activeModel)}
              </span>
            )}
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
              ? store.isSyncing && !store.syncConfig?.spreadsheetName
                ? `Đang tải dữ liệu ${formatModelBadgeLabel(store.activeModel)} từ Google Sheets...`
                : `Kết nối trực tiếp Google Sheets${
                    store.syncConfig?.spreadsheetName
                      ? `: ${store.syncConfig.spreadsheetName}`
                      : ''
                  }${
                    store.syncConfig?.lastSyncedAt
                      ? ` · Cập nhật lúc ${formatSyncedAt(store.syncConfig.lastSyncedAt)}`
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

          {canEdit && (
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
          )}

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

        {canEdit && activeTab === 'plan' && store.planRows.length > 0 && (
          <div className="op-toolbar-right">
            <button
              type="button"
              className="btn btn-sm"
              onClick={openNewPlanModal}
            >
              <Plus size={14} />
              Thêm dòng
            </button>
          </div>
        )}
      </div>

      {/* Loading Skeleton or Empty State when no Plan ship data */}
      {(activeTab === 'plan' || activeTab === 'pk' || activeTab === 'summary') &&
        store.planRows.length === 0 &&
        (store.isSyncing || store.syncStatus === 'syncing' ? (
          <TableLoadingSkeleton
            title={`Đang tải dữ liệu ${formatModelBadgeLabel(store.activeModel)} từ Google Sheets...`}
            subtitle="Vui lòng chờ giây lát, hệ thống đang đồng bộ Plan ship, Check sheet PK & Master A1."
            rows={7}
          />
        ) : (
          <div className="op-dropzone">
            <div className="op-dropzone-icon">
              <Sheet size={22} />
            </div>
            <div className="op-dropzone-title">
              Chưa có dữ liệu Plan ship
            </div>
            <div className="op-dropzone-desc">
              Dữ liệu được tải trực tiếp từ <strong>Google Sheets</strong> (<code>A1</code>,{' '}
              <code>Plan ship</code>). Dữ liệu <strong>Master A1</strong> hiện có:{' '}
              <strong>{store.a1Rows.length} SKU</strong>.
            </div>
            <div className="op-dropzone-actions">
              <button
                type="button"
                className="btn btn-sm btn-primary"
                onClick={() => setDcModalOpen(true)}
              >
                <FileSpreadsheet size={14} />
                Làm từ file DC
              </button>
              {canEdit && (
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={openGsModal}
                >
                  <Sheet size={14} />
                  {store.isLiveDb ? 'Cài đặt DB' : 'Kết nối Google Sheets'}
                </button>
              )}
              {canEdit && (
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={openNewPlanModal}
                >
                  <Plus size={14} />
                  Nhập tay 1 dòng
                </button>
              )}
            </div>
          </div>
        ))}

      {/* ---------------- TAB 1: PLAN SHIP ---------------- */}
      {activeTab === 'plan' && store.planRows.length > 0 && (
        <section className="op-panel">
          {(store.isSyncing || store.syncStatus === 'syncing') && (
            <div className="op-panel-loading-bar" aria-hidden="true" />
          )}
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

          <div
            className={`op-table-wrap${planScrolledX ? ' is-plan-stacked' : ''}`}
            onScroll={(e) => {
              const next = e.currentTarget.scrollLeft > 400;
              if (next !== planScrolledX) setPlanScrolledX(next);
            }}
          >
            <table className="op-table op-plan-table">
              <thead>
                <tr>
                  <th className="sticky-col-1">#</th>
                  <th>Key SKU</th>
                  <th>Week</th>
                  <th className="is-input-col">Ship date</th>
                  <th>Model</th>
                  <th>Model+Des</th>
                  <th className="is-input-col sticky-plan-sku">Mã hàng</th>
                  <th className="is-input-col sticky-plan-qty">Q&apos;ty</th>
                  <th className="is-input-col sticky-plan-dn">DN</th>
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
                  {canEdit && <th>Sửa</th>}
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
                      <td className="mono is-input-cell sticky-plan-sku">{row.sku}</td>
                      <td className="num is-input-cell sticky-plan-qty">
                        <strong>{fmtNum(row.qty)}</strong>
                      </td>
                      <td className="mono is-input-cell sticky-plan-dn">{row.dn}</td>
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
                      {canEdit && (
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
                              setPlanEditOriginal({ ...row });
                              setPlanFormErrors({});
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
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <PaginationBar
            page={planPage}
            totalPages={planTotalPages}
            totalItems={filteredPlanRows.length}
            unit="dòng"
            onChange={setPlanPage}
          />
        </section>
      )}

      {/* ---------------- TAB 2: CHECK SHEET PK ---------------- */}
      {activeTab === 'pk' && store.planRows.length > 0 && (
        <section className="op-panel">
          {(store.isSyncing || store.syncStatus === 'syncing') && (
            <div className="op-panel-loading-bar" aria-hidden="true" />
          )}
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
            <div className="op-toolbar-right">
              {pkCopyMode ? (
                <>
                  <span className="op-pk-copy-count">
                    Đã chọn: <strong>{pkSelection.selectedCount}</strong> /{' '}
                    {fmtNum(pkSelection.totalCount)}
                  </span>
                  <button
                    type="button"
                    className="btn btn-sm btn-primary"
                    disabled={pkSelection.selectedCount === 0 || pkCopying}
                    onClick={handleCopySelectedPkRows}
                  >
                    {pkCopying ? (
                      <Loader2 size={14} className="op-spin" />
                    ) : (
                      <Copy size={14} />
                    )}
                    Copy ({pkSelection.selectedCount} dòng)
                  </button>
                  <button
                    type="button"
                    className="btn btn-sm"
                    onClick={handleTogglePkCopyMode}
                  >
                    <X size={14} />
                    Thoát copy
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={handleTogglePkCopyMode}
                >
                  <Copy size={14} />
                  Chế độ Copy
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
              <span>
                {pkCopyMode
                  ? 'Đang ở chế độ Copy: tick chọn dòng (hoặc ô tiêu đề để chọn tất cả đang lọc). Chỉ copy từ cột Ngày → Tổng hộp và giữ nguyên màu pallet.'
                  : <>Chỉnh sửa SL / Remark tại tab <strong>Plan ship</strong> để tự động lưu Google Sheets &amp; chia lại pallet.</>}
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

          <div
            className={`op-table-wrap${pkScrolledX ? ' is-pk-stacked' : ''}`}
            onScroll={(e) => {
              const next = e.currentTarget.scrollLeft > 260;
              if (next !== pkScrolledX) setPkScrolledX(next);
            }}
          >
            <table className={`op-table op-pk-table${pkCopyMode ? ' is-copy-mode' : ''}`}>
              <thead>
                <tr>
                  <th
                    className="sticky-col-1"
                    title={
                      pkCopyMode
                        ? pkSelection.allSelected
                          ? 'Bỏ chọn tất cả dòng đang lọc'
                          : 'Chọn tất cả dòng đang lọc'
                        : undefined
                    }
                  >
                    {pkCopyMode ? (
                      <input
                        ref={pkSelectAllRef}
                        type="checkbox"
                        className="op-pk-checkbox"
                        checked={pkSelection.allSelected}
                        disabled={filteredPkRows.length === 0}
                        aria-label="Chọn tất cả pallet đang lọc"
                        onChange={handleToggleAllPk}
                      />
                    ) : (
                      'NO'
                    )}
                  </th>
                  <th>Người kiểm tra</th>
                  <th>Phân loại JP</th>
                  <th>Ngày</th>
                  <th>Model</th>
                  <th className="sticky-pk-sku">Mã hàng</th>
                  <th className="sticky-pk-dn">DN</th>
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
                </tr>
              </thead>
              <tbody>
                {visiblePkRows.map((row) => {
                  const groupBg = !row.missingMaster
                    ? pkGroupColorMap.get(buildMultiPalletGroupKey(row))
                    : null;
                  const isCopySelected = pkCopyMode && pkSelectedIds.has(row.id);
                  return (
                    <tr
                      key={row.id}
                      className={`${row.missingMaster ? 'is-missing ' : ''}${!row.isFullPallet ? 'is-nonfull ' : ''}${groupBg ? 'is-pk-grouped ' : ''}${isCopySelected ? 'is-copy-selected' : ''}`}
                      style={groupBg ? { '--op-group-bg': groupBg } : undefined}
                    >
                    <td
                      className={`ctr sticky-col-1${pkCopyMode ? ' op-pk-check-cell' : ''}`}
                      onClick={pkCopyMode ? () => handleTogglePkRow(row.id) : undefined}
                    >
                      {pkCopyMode ? (
                        <input
                          type="checkbox"
                          className="op-pk-checkbox"
                          checked={isCopySelected}
                          aria-label={`Chọn pallet ${row.no} - ${row.sku}`}
                          onClick={(e) => e.stopPropagation()}
                          onChange={() => handleTogglePkRow(row.id)}
                        />
                      ) : (
                        row.no
                      )}
                    </td>
                    <td className="ctr">
                      {row.checker || '—'}
                    </td>
                    <td className="ctr">{row.boxPerLayerJp || '-'}</td>
                    <td className="ctr">{formatDisplayDate(row.shipDate)}</td>
                    <td className="ctr">{row.model || '-'}</td>
                    <td className="mono sticky-pk-sku">{row.sku}</td>
                    <td className="mono sticky-pk-dn">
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
                    <td title={row.remark || ''}>{row.remark || ''}</td>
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
                      <strong>{fmtNum(row.palletQty)}</strong>
                    </td>
                    <td className="num">{fmtNum(row.emptyBoxes)}</td>
                    <td className="num">{fmtNum(row.filledBoxes)}</td>
                    <td className="num">
                      <strong>{fmtNum(row.totalBoxes)}</strong>
                    </td>
                  </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <PaginationBar
            page={pkPage}
            totalPages={pkTotalPages}
            totalItems={filteredPkRows.length}
            unit="pallet"
            onChange={setPkPage}
          />
        </section>
      )}

      {/* ---------------- TAB 3: SUMMARY MATRIX (Sheet4) ---------------- */}
      {activeTab === 'summary' && store.planRows.length > 0 && (
        <section className="op-panel">
          {(store.isSyncing || store.syncStatus === 'syncing') && (
            <div className="op-panel-loading-bar" aria-hidden="true" />
          )}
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
          {(store.isSyncing || store.syncStatus === 'syncing') && store.a1Rows.length > 0 && (
            <div className="op-panel-loading-bar" aria-hidden="true" />
          )}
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
            {canEdit && (
              <div className="op-toolbar-right">
                <button
                  type="button"
                  className="btn btn-sm btn-primary"
                  onClick={openNewA1Modal}
                >
                  <Plus size={14} />
                  Thêm SKU
                </button>
              </div>
            )}
          </div>

          {store.a1Rows.length === 0 ? (
            store.isSyncing || store.syncStatus === 'syncing' ? (
              <TableLoadingSkeleton
                title={`Đang tải dữ liệu Master A1 (${formatModelBadgeLabel(store.activeModel)})...`}
                subtitle="Vui lòng chờ giây lát, hệ thống đang đọc quy cách đóng gói từ Google Sheets."
                rows={6}
                compact
              />
            ) : (
              <div className="op-empty">
                Chưa có dữ liệu Master A1. Hãy kết nối <strong>Google Sheets</strong> và bấm{' '}
                <strong>Làm mới</strong> để tải sheet <code>A1</code>, hoặc bấm{' '}
                <strong>Thêm SKU</strong> để thêm thủ công.
              </div>
            )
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
                      {canEdit && <th>Sửa</th>}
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
                          {canEdit && (
                            <td className="ctr">
                              <button
                                type="button"
                                className="op-row-btn"
                                title="Sửa SKU"
                                disabled={store.isSavingA1}
                                onClick={() => {
                                  setA1Form({
                                    ...EMPTY_A1_FORM,
                                    ...row,
                                    ct: String(row.ct ?? ''),
                                    boxPerLayer: String(row.boxPerLayer ?? ''),
                                    layerPerPallet: String(row.layerPerPallet ?? ''),
                                  });
                                  setA1EditOriginal({ ...row });
                                  setA1FormErrors({});
                                  setA1ShowExtraDims(
                                    Boolean(row.boxSize || row.emptyBoxDim),
                                  );
                                  setA1ModalOpen(true);
                                }}
                              >
                                <Pencil size={13} />
                              </button>
                              <button
                                type="button"
                                className="op-row-btn is-danger"
                                title="Xóa SKU"
                                disabled={store.isSavingA1}
                                onClick={() => handleDeleteA1Row(row)}
                              >
                                <Trash2 size={13} />
                              </button>
                            </td>
                          )}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              <PaginationBar
                page={a1Page}
                totalPages={a1TotalPages}
                totalItems={filteredA1Rows.length}
                unit="SKU"
                onChange={setA1Page}
              />
            </>
          )}
        </section>
      )}

      {/* ---------------- MODAL: ADD / EDIT PLAN SHIP ROW ---------------- */}
      <Modal
        id="op-plan-modal"
        open={planModalOpen}
        title={planForm.id ? 'Chỉnh sửa dòng Plan ship' : 'Thêm dòng Plan ship'}
        onClose={closePlanModal}
        footer={
          <>
            <button
              type="button"
              className="btn"
              disabled={planFormSubmitting || store.isAppending}
              onClick={closePlanModal}
            >
              Hủy
            </button>
            <button
              type="submit"
              form="op-plan-form"
              className="btn btn-primary"
              disabled={planFormSubmitting || store.isAppending}
            >
              {planFormSubmitting || store.isAppending ? (
                <Loader2 size={14} className="op-spin" />
              ) : null}
              {store.isLiveDb
                ? planFormSubmitting || store.isAppending
                  ? 'Đang ghi Google Sheets...'
                  : planForm.id
                    ? 'Lưu & Đồng bộ Google Sheets'
                    : 'Lưu vào Google Sheets'
                : 'Lưu dòng'}
            </button>
          </>
        }
      >
        <form
          id="op-plan-form"
          className="op-form-grid"
          noValidate
          onSubmit={handleSavePlanForm}
        >
          {store.isLiveDb && (
            <div
              className="op-form-field full op-form-note"
              style={{ marginBottom: 2 }}
            >
              {planForm.id
                ? 'Chỉnh sửa sẽ lưu trực tiếp vào đúng dòng trên Google Sheets, tự động nối tiếp thông tin thay đổi vào cột Remark (giữ nguyên mã SW/Batch gốc) và chia lại pallet + hộp trống bên Check sheet PK.'
                : `Dữ liệu sẽ được tự động trim khoảng trắng 2 đầu, ghi nối vào dòng cuối cùng tiếp theo trên Google Sheets (hiện có ${fmtNum(store.planRows.length)} dòng dữ liệu) và tự tách pallet sang "${store.columnMapping?.pkDest?.sheetName || 'Check sheet PK'}".`}
            </div>
          )}

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-shipdate">
              Ship date *
            </label>
            <input
              id="op-plan-shipdate"
              type="date"
              className={`op-form-input${planFormErrors.shipDate ? ' is-invalid' : ''}`}
              value={planForm.shipDate}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, shipDate: e.target.value }));
                resetPlanFieldError('shipDate');
              }}
            />
            {planFormErrors.shipDate && (
              <span className="op-field-error">{planFormErrors.shipDate}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-dn">
              DN
            </label>
            <input
              id="op-plan-dn"
              type="text"
              maxLength={50}
              className={`op-form-input${planFormErrors.dn ? ' is-invalid' : ''}`}
              placeholder="VD: 86831750"
              value={planForm.dn}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, dn: e.target.value }));
                resetPlanFieldError('dn');
              }}
              onBlur={(e) =>
                setPlanForm((f) => ({
                  ...f,
                  dn: trimCollapseText(e.target.value),
                }))
              }
            />
            {planFormErrors.dn ? (
              <span className="op-field-error">{planFormErrors.dn}</span>
            ) : (
              planFormPreview?.check?.warnings?.dn && (
                <span className="op-field-warn">
                  {planFormPreview.check.warnings.dn}
                </span>
              )
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-sku">
              Mã hàng (SKU) *
            </label>
            <input
              id="op-plan-sku"
              type="text"
              maxLength={80}
              className={`op-form-input${planFormErrors.sku ? ' is-invalid' : ''}`}
              placeholder="VD: GA11760-GB"
              value={planForm.sku}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, sku: e.target.value }));
                resetPlanFieldError('sku');
              }}
              onBlur={(e) =>
                setPlanForm((f) => ({
                  ...f,
                  sku: trimCollapseText(e.target.value).toUpperCase(),
                }))
              }
            />
            {planFormErrors.sku && (
              <span className="op-field-error">{planFormErrors.sku}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-qty">
              Q&apos;ty / số lượng *
            </label>
            <input
              id="op-plan-qty"
              type="text"
              inputMode="numeric"
              className={`op-form-input${planFormErrors.qty ? ' is-invalid' : ''}`}
              placeholder="VD: 1420"
              value={planForm.qty}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, qty: e.target.value }));
                resetPlanFieldError('qty');
              }}
              onBlur={(e) =>
                setPlanForm((f) => ({
                  ...f,
                  qty: String(e.target.value || '')
                    .replace(/[\s\u00A0,]+/g, '')
                    .trim(),
                }))
              }
            />
            {planFormErrors.qty && (
              <span className="op-field-error">{planFormErrors.qty}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-country">
              Country (Thị trường)
            </label>
            <input
              id="op-plan-country"
              type="text"
              maxLength={20}
              className={`op-form-input${planFormErrors.country ? ' is-invalid' : ''}`}
              placeholder="US, CA, UK, NL, JP..."
              value={planForm.country}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, country: e.target.value }));
                resetPlanFieldError('country');
              }}
              onBlur={(e) =>
                setPlanForm((f) => ({
                  ...f,
                  country: trimCollapseText(e.target.value).toUpperCase(),
                }))
              }
            />
            {planFormErrors.country && (
              <span className="op-field-error">{planFormErrors.country}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-fwd">
              Forwarder
            </label>
            <input
              id="op-plan-fwd"
              type="text"
              maxLength={60}
              className={`op-form-input${planFormErrors.forwarder ? ' is-invalid' : ''}`}
              placeholder="DGF, DSV, DHL Express..."
              value={planForm.forwarder}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, forwarder: e.target.value }));
                resetPlanFieldError('forwarder');
              }}
              onBlur={(e) =>
                setPlanForm((f) => ({
                  ...f,
                  forwarder: trimCollapseText(e.target.value),
                }))
              }
            />
            {planFormErrors.forwarder && (
              <span className="op-field-error">{planFormErrors.forwarder}</span>
            )}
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
              onChange={(val) => {
                setPlanForm((f) => ({ ...f, ncuCu: val }));
                resetPlanFieldError('ncuCu');
              }}
            />
            {planFormErrors.ncuCu && (
              <span className="op-field-error">{planFormErrors.ncuCu}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-plan-remark">
              REMARK
            </label>
            <input
              id="op-plan-remark"
              type="text"
              maxLength={500}
              className={`op-form-input${planFormErrors.remark ? ' is-invalid' : ''}`}
              placeholder="Batch / ghi chú (hệ thống sẽ giữ nguyên mã gốc khi sửa)..."
              value={planForm.remark}
              onChange={(e) => {
                setPlanForm((f) => ({ ...f, remark: e.target.value }));
                resetPlanFieldError('remark');
              }}
              onBlur={(e) =>
                setPlanForm((f) => ({
                  ...f,
                  remark: trimCollapseText(e.target.value),
                }))
              }
            />
            {planFormErrors.remark && (
              <span className="op-field-error">{planFormErrors.remark}</span>
            )}
          </div>

          {planFormPreview?.computed && (
            <div className="op-form-field full">
              <div className="op-preview-box" style={{ flexDirection: 'column', alignItems: 'flex-start', gap: 6 }}>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 14 }}>
                  {planFormPreview.computed.missingMaster ? (
                    <span style={{ color: '#dc2626', fontWeight: 600 }}>
                      ⚠ SKU <code>{planFormPreview.computed.keySku}</code> chưa có
                      trong Master A1 (vẫn ghi vào Plan ship được, cần bổ sung A1
                      để chia pallet chính xác).
                    </span>
                  ) : (
                    <>
                      <span>
                        Khớp Master A1:{' '}
                        <strong>
                          {fmtNum(planFormPreview.computed.qtyPerFullPL)} pcs/PL
                        </strong>
                      </span>
                      <span>
                        Chia thành{' '}
                        <strong>{planFormPreview.parts.length} pallet</strong>:{' '}
                        <code>
                          {planFormPreview.parts.map((p) => p.qty).join(' + ')}
                        </code>
                      </span>
                    </>
                  )}
                </div>
                {planForm.id && (
                  <div style={{ fontSize: 11.5 }}>
                    Remark sau khi lưu:{' '}
                    <code>{planFormPreview.mergedRemarkPreview || '(Trống)'}</code>
                  </div>
                )}
              </div>
            </div>
          )}
        </form>
      </Modal>

      {/* ---------------- MODAL: ADD / EDIT MASTER A1 ---------------- */}
      <Modal
        id="op-a1-modal"
        open={a1ModalOpen}
        title={a1Form.id ? 'Chỉnh sửa Master A1' : 'Thêm SKU vào Master A1'}
        onClose={closeA1Modal}
        footer={
          <>
            <button
              type="button"
              className="btn"
              disabled={a1FormSubmitting || store.isSavingA1}
              onClick={closeA1Modal}
            >
              Hủy
            </button>
            <button
              type="submit"
              form="op-a1-form"
              className="btn btn-primary"
              disabled={a1FormSubmitting || store.isSavingA1}
            >
              {a1FormSubmitting || store.isSavingA1 ? (
                <Loader2 size={14} className="op-spin" />
              ) : null}
              {store.isLiveDb
                ? a1FormSubmitting || store.isSavingA1
                  ? 'Đang lưu Google Sheets...'
                  : 'Lưu SKU vào Google Sheets'
                : 'Lưu SKU'}
            </button>
          </>
        }
      >
        <form
          id="op-a1-form"
          className="op-form-grid"
          noValidate
          onSubmit={handleSaveA1Form}
        >
          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-a1-model">
              Model
            </label>
            <input
              id="op-a1-model"
              type="text"
              maxLength={40}
              className={`op-form-input${a1FormErrors.model ? ' is-invalid' : ''}`}
              placeholder="VD: CGY4"
              value={a1Form.model}
              onChange={(e) => {
                setA1Form((f) => ({ ...f, model: e.target.value }));
                resetA1FieldError('model');
              }}
              onBlur={(e) =>
                setA1Form((f) => ({
                  ...f,
                  model: trimCollapseText(e.target.value).toUpperCase(),
                }))
              }
            />
            {a1FormErrors.model && (
              <span className="op-field-error">{a1FormErrors.model}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-a1-sku">
              SKU * (JP thêm đuôi -JP)
            </label>
            <input
              id="op-a1-sku"
              type="text"
              maxLength={80}
              className={`op-form-input${a1FormErrors.sku ? ' is-invalid' : ''}`}
              placeholder="VD: GA11760-GB hoặc GA11760-CA-JP"
              value={a1Form.sku}
              onChange={(e) => {
                setA1Form((f) => ({ ...f, sku: e.target.value }));
                resetA1FieldError('sku');
              }}
              onBlur={(e) =>
                setA1Form((f) => ({
                  ...f,
                  sku: trimCollapseText(e.target.value).toUpperCase(),
                }))
              }
            />
            {a1FormErrors.sku && (
              <span className="op-field-error">{a1FormErrors.sku}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-a1-ct">
              CT (pcs / hộp) *
            </label>
            <input
              id="op-a1-ct"
              type="text"
              inputMode="numeric"
              className={`op-form-input${a1FormErrors.ct ? ' is-invalid' : ''}`}
              placeholder="VD: 10"
              value={a1Form.ct}
              onChange={(e) => {
                setA1Form((f) => ({ ...f, ct: e.target.value }));
                resetA1FieldError('ct');
              }}
              onBlur={(e) =>
                setA1Form((f) => ({
                  ...f,
                  ct: String(e.target.value || '')
                    .replace(/[\s\u00A0,]+/g, '')
                    .trim(),
                }))
              }
            />
            {a1FormErrors.ct && (
              <span className="op-field-error">{a1FormErrors.ct}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-a1-bpl">
              Box / layer *
            </label>
            <input
              id="op-a1-bpl"
              type="text"
              inputMode="numeric"
              className={`op-form-input${a1FormErrors.boxPerLayer ? ' is-invalid' : ''}`}
              placeholder="VD: 16"
              value={a1Form.boxPerLayer}
              onChange={(e) => {
                setA1Form((f) => ({ ...f, boxPerLayer: e.target.value }));
                resetA1FieldError('boxPerLayer');
              }}
              onBlur={(e) =>
                setA1Form((f) => ({
                  ...f,
                  boxPerLayer: String(e.target.value || '')
                    .replace(/[\s\u00A0,]+/g, '')
                    .trim(),
                }))
              }
            />
            {a1FormErrors.boxPerLayer && (
              <span className="op-field-error">{a1FormErrors.boxPerLayer}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-a1-lpp">
              Layer / pallet *
            </label>
            <input
              id="op-a1-lpp"
              type="text"
              inputMode="numeric"
              className={`op-form-input${a1FormErrors.layerPerPallet ? ' is-invalid' : ''}`}
              placeholder="VD: 6"
              value={a1Form.layerPerPallet}
              onChange={(e) => {
                setA1Form((f) => ({ ...f, layerPerPallet: e.target.value }));
                resetA1FieldError('layerPerPallet');
              }}
              onBlur={(e) =>
                setA1Form((f) => ({
                  ...f,
                  layerPerPallet: String(e.target.value || '')
                    .replace(/[\s\u00A0,]+/g, '')
                    .trim(),
                }))
              }
            />
            {a1FormErrors.layerPerPallet && (
              <span className="op-field-error">{a1FormErrors.layerPerPallet}</span>
            )}
          </div>

          <div className="op-form-field">
            <label className="op-form-label" htmlFor="op-a1-plsize">
              Pallet size
            </label>
            <input
              id="op-a1-plsize"
              type="text"
              maxLength={120}
              className={`op-form-input${a1FormErrors.palletSize ? ' is-invalid' : ''}`}
              placeholder="Pallet gỗ 1200x1000 / pallet nhựa 1100*1100"
              value={a1Form.palletSize}
              onChange={(e) => {
                setA1Form((f) => ({ ...f, palletSize: e.target.value }));
                resetA1FieldError('palletSize');
              }}
              onBlur={(e) =>
                setA1Form((f) => ({
                  ...f,
                  palletSize: trimCollapseText(e.target.value),
                }))
              }
            />
            {a1FormErrors.palletSize && (
              <span className="op-field-error">{a1FormErrors.palletSize}</span>
            )}
          </div>

          <div className="op-form-field full">
            <button
              type="button"
              style={{ textAlign: 'left', background: 'transparent', border: 'none', padding: 0, cursor: 'pointer', color: 'var(--text-muted)', fontSize: 12, fontWeight: 600 }}
              onClick={() => setA1ShowExtraDims((v) => !v)}
            >
              {a1ShowExtraDims ? '▾' : '▸'} Kích thước tùy chọn (Box size, Thùng trống)
            </button>
          </div>

          {a1ShowExtraDims && (
            <>
              <div className="op-form-field">
                <label className="op-form-label" htmlFor="op-a1-boxsize">
                  Box size
                </label>
                <input
                  id="op-a1-boxsize"
                  type="text"
                  maxLength={120}
                  className={`op-form-input${a1FormErrors.boxSize ? ' is-invalid' : ''}`}
                  placeholder="VD: 300x200x150"
                  value={a1Form.boxSize}
                  onChange={(e) => {
                    setA1Form((f) => ({ ...f, boxSize: e.target.value }));
                    resetA1FieldError('boxSize');
                  }}
                  onBlur={(e) =>
                    setA1Form((f) => ({
                      ...f,
                      boxSize: trimCollapseText(e.target.value),
                    }))
                  }
                />
                {a1FormErrors.boxSize && (
                  <span className="op-field-error">{a1FormErrors.boxSize}</span>
                )}
              </div>

              <div className="op-form-field">
                <label className="op-form-label" htmlFor="op-a1-emptybox">
                  Thùng trống
                </label>
                <input
                  id="op-a1-emptybox"
                  type="text"
                  maxLength={120}
                  className={`op-form-input${a1FormErrors.emptyBoxDim ? ' is-invalid' : ''}`}
                  placeholder="VD: 162*171*183.5"
                  value={a1Form.emptyBoxDim}
                  onChange={(e) => {
                    setA1Form((f) => ({ ...f, emptyBoxDim: e.target.value }));
                    resetA1FieldError('emptyBoxDim');
                  }}
                  onBlur={(e) =>
                    setA1Form((f) => ({
                      ...f,
                      emptyBoxDim: trimCollapseText(e.target.value),
                    }))
                  }
                />
                {a1FormErrors.emptyBoxDim && (
                  <span className="op-field-error">{a1FormErrors.emptyBoxDim}</span>
                )}
              </div>
            </>
          )}

          <div className="op-form-field full">
            <div className="op-preview-box">
              <span>
                Tự tính Box/PL <em>(Box/layer × Layer/pallet)</em>:{' '}
                <strong>
                  {(Number(String(a1Form.boxPerLayer || '').replace(/[\s,]/g, '')) || 0) *
                    (Number(String(a1Form.layerPerPallet || '').replace(/[\s,]/g, '')) || 0)}
                </strong>
              </span>
              <span>
                Tự tính Q&apos;ty/pallet <em>(Box/PL × CT)</em>:{' '}
                <strong>
                  {fmtNum(
                    (Number(String(a1Form.boxPerLayer || '').replace(/[\s,]/g, '')) || 0) *
                      (Number(String(a1Form.layerPerPallet || '').replace(/[\s,]/g, '')) || 0) *
                      (Number(String(a1Form.ct || '').replace(/[\s,]/g, '')) || 0),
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
        columnMapping={store.columnMapping}
        columnMappingMeta={store.columnMappingMeta}
        isSavingMapping={store.isSavingMapping}
        onSaveColumnMapping={store.saveColumnMapping}
        onCommit={store.appendFromDcShipment}
        showToast={showToast}
      />

      <ModelManagerModal
        open={modelModalOpen}
        models={store.models || []}
        activeModelKey={store.activeModelKey}
        isSaving={store.isSavingModel}
        onClose={() => setModelModalOpen(false)}
        onInspectSpreadsheet={store.inspectModelSpreadsheet}
        onSaveModel={store.saveModel}
        onToggleStatus={store.toggleModelStatus}
        onSelectModel={handleSwitchModelClean}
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
                onClick={async () => {
                  const ok = await confirm({
                    title: 'Ngắt kết nối Google Sheets Live DB?',
                    message:
                      'Chuyển về chế độ Offline Excel. Bạn có thể kết nối lại bất cứ lúc nào.',
                    variant: 'warning',
                    confirmText: 'Ngắt kết nối',
                    cancelText: 'Hủy',
                  });
                  if (ok) {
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
            Sheets (không cache vào <code>localStorage</code>). Hệ thống chỉ tải khi mở trang
            hoặc bấm nút <strong>Làm mới</strong> để tránh giật bảng và xung đột khi đang sửa.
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
            </div>
          )}
        </div>
      </Modal>
    </div>
  );
}
