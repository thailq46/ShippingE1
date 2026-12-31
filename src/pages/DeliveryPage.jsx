import {useCallback, useEffect, useRef, useState} from 'react';
import {createPortal, flushSync} from 'react-dom';
import {useConfirm} from '../components/common/ConfirmDialog';
import {Select} from '../components/common/Select';
import {DeliveryNotePaper} from '../components/delivery/DeliveryNotePaper';
import {
  ExcelMiniToolbar,
  FONT_SIZES,
} from '../components/delivery/ExcelMiniToolbar';
import {FilterBar} from '../components/delivery/FilterBar';
import {ReconciliationBar} from '../components/delivery/ReconciliationBar';
import {TripCardsGrid} from '../components/delivery/TripCardsGrid';
import {TripDetailsEditor} from '../components/delivery/TripDetailsEditor';
import {UploadPanel} from '../components/delivery/UploadPanel';
import {
  ExcelJS,
  appendTripWorksheet,
  cloneTripPaperForExport,
  exportTripPaperToXlsx,
  exportWorkbookBufferAndDownload,
  getUniqueWorksheetName,
} from '../services/excelExporter';
import {getTripMetricLabel, getTripMetricValue} from '../utils/tripMetrics';

export function DeliveryPage({
  store,
  templateManager,
  truckInputRef,
  shipmentInputRef,
  onOpenSignature,
  onOpenPageSetup,
  showToast,
}) {
  const confirm = useConfirm();
  const {
    trips,
    filteredTrips,
    activeTrip,
    previewTrip,
    selectedTripId,
    setSelectedTripId,
    forwarderFilter,
    setForwarderFilter,
    searchKeyword,
    setSearchKeyword,
    shipmentFiles,
    pageSetup,
    truckStatus,
    isImportingTruck,
    isImportingShipment,
    modelTotals,
    tripDrafts,
    hasUnsavedDrafts,
    handleTruckInfoUpload,
    handleShipmentFilesUpload,
    getTripDetailsValues,
    stageTripDetail,
    saveTripDetails,
    updateTripField,
    recordTripFieldHistory,
    applyCellFormatting,
    updateCellContent,
    undoLastOperationEdit,
  } = store;

  const isBlank = !activeTrip;
  const paperRef = useRef(null);
  const exportStagingRef = useRef(null);
  const [editorOpen, setEditorOpen] = useState(false);
  const [selectedCells, setSelectedCells] = useState([]);
  const [activeCellKey, setActiveCellKey] = useState(null);
  const [toolbarPos, setToolbarPos] = useState(null);
  const [pendingToolbarAction, setPendingToolbarAction] = useState(null);
  const [exportingTrip, setExportingTrip] = useState(null);
  const [printTrips, setPrintTrips] = useState(null);
  const anchorCellRef = useRef(null);
  const printContainerRef = useRef(null);

  const closeToolbar = useCallback(() => {
    setToolbarPos(null);
    setPendingToolbarAction(null);
  }, []);

  const clearPendingToolbarAction = useCallback(() => {
    setPendingToolbarAction(null);
  }, []);

  const openToolbarForActiveCell = useCallback(
    (actionType) => {
      if (!activeCellKey || !paperRef.current) return;
      const cellEl = paperRef.current.querySelector(
        `[data-format-key="${activeCellKey}"]`,
      );
      if (cellEl) {
        const rect = cellEl.getBoundingClientRect();
        setToolbarPos(
          (prev) =>
            prev || {
              left: Math.min(Math.max(8, rect.left), window.innerWidth - 380),
              top:
                rect.bottom + 56 > window.innerHeight
                  ? Math.max(8, rect.top - 48)
                  : rect.bottom + 6,
            },
        );
      }
      if (actionType) {
        setPendingToolbarAction({type: actionType, nonce: Date.now()});
      }
    },
    [activeCellKey],
  );

  useEffect(() => {
    setEditorOpen(false);
    setSelectedCells([]);
    setActiveCellKey(null);
    setToolbarPos(null);
    setPendingToolbarAction(null);
  }, [activeTrip?.id]);

  // Global outside click + formatting/undo shortcuts + scroll hide toolbar
  useEffect(() => {
    const handleOutside = (e) => {
      if (
        e.target.closest?.('.excel-mini-toolbar') ||
        e.target.closest?.('.excel-color-menu') ||
        e.target.closest?.('.excel-colors-overlay') ||
        e.target.closest?.('[data-format-key]')
      ) {
        return;
      }
      setToolbarPos(null);
      setPendingToolbarAction(null);
      setSelectedCells([]);
      setActiveCellKey(null);
    };

    const handleKeyDown = (e) => {
      if (!activeTrip) return;
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();
      const target = e.target;
      const isOutsideCellInput =
        target.matches?.('input, textarea, [contenteditable="true"]') &&
        !target.closest?.('[data-format-key]');

      if (mod && !e.shiftKey && !e.altKey && key === 'z') {
        if (!target.matches?.('input, textarea, [contenteditable="true"]')) {
          if (undoLastOperationEdit(activeTrip.id)) {
            e.preventDefault();
          }
        }
        return;
      }

      if (selectedCells.length === 0 || isOutsideCellInput) return;

      const currentFormat =
        activeTrip.operationFormatting?.[activeCellKey] || {};

      // Ctrl+B / Ctrl+I / Ctrl+U
      if (mod && !e.shiftKey && !e.altKey) {
        if (key === 'b') {
          e.preventDefault();
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'bold',
            !currentFormat.bold,
          );
          return;
        }
        if (key === 'i') {
          e.preventDefault();
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'italic',
            !currentFormat.italic,
          );
          return;
        }
        if (key === 'u') {
          e.preventDefault();
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'underline',
            !currentFormat.underline,
          );
          return;
        }
      }

      // Ctrl+Shift+L/E/R (align), Ctrl+Shift+F (font), Ctrl+Shift+</> (font size)
      if (mod && e.shiftKey && !e.altKey) {
        if (key === 'l') {
          e.preventDefault();
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'alignment',
            'left',
          );
          return;
        }
        if (key === 'e') {
          e.preventDefault();
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'alignment',
            'center',
          );
          return;
        }
        if (key === 'r') {
          e.preventDefault();
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'alignment',
            'right',
          );
          return;
        }
        if (key === 'f') {
          e.preventDefault();
          openToolbarForActiveCell('fontFamily');
          return;
        }
        if (e.key === '>' || e.key === '.' || e.code === 'Period') {
          e.preventDefault();
          const currentSize = Number(currentFormat.fontSize || 12);
          const nextSize =
            FONT_SIZES.find((s) => s > currentSize) ??
            FONT_SIZES[FONT_SIZES.length - 1];
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'fontSize',
            String(nextSize),
          );
          return;
        }
        if (e.key === '<' || e.key === ',' || e.code === 'Comma') {
          e.preventDefault();
          const currentSize = Number(currentFormat.fontSize || 12);
          const prevSize =
            [...FONT_SIZES].reverse().find((s) => s < currentSize) ??
            FONT_SIZES[0];
          applyCellFormatting(
            activeTrip.id,
            selectedCells,
            'fontSize',
            String(prevSize),
          );
          return;
        }
      }

      // Alt+Shift+A (text color), Alt+Shift+H (fill color)
      if (!mod && e.altKey && e.shiftKey) {
        if (key === 'a') {
          e.preventDefault();
          openToolbarForActiveCell('fontColor');
          return;
        }
        if (key === 'h') {
          e.preventDefault();
          openToolbarForActiveCell('fillColor');
        }
      }
    };

    const handleScroll = () => setToolbarPos(null);

    document.addEventListener('click', handleOutside);
    document.addEventListener('keydown', handleKeyDown);
    window.addEventListener('scroll', handleScroll, true);
    return () => {
      document.removeEventListener('click', handleOutside);
      document.removeEventListener('keydown', handleKeyDown);
      window.removeEventListener('scroll', handleScroll, true);
    };
  }, [
    activeTrip,
    activeCellKey,
    selectedCells,
    applyCellFormatting,
    undoLastOperationEdit,
    openToolbarForActiveCell,
  ]);

  const handleSelectCell = (event, formatKey) => {
    if (isBlank) return;
    if (event.shiftKey && anchorCellRef.current) {
      setSelectedCells((prev) =>
        prev.includes(formatKey) ? prev : [...prev, formatKey],
      );
    } else {
      anchorCellRef.current = formatKey;
      setSelectedCells([formatKey]);
    }
    setActiveCellKey(formatKey);
  };

  const handleFocusEditableCell = (formatKey) => {
    if (isBlank || !formatKey) return;
    anchorCellRef.current = formatKey;
    setSelectedCells((prev) => (prev.includes(formatKey) ? prev : [formatKey]));
    setActiveCellKey(formatKey);
  };

  const handleContextMenuCell = (event, formatKey) => {
    if (isBlank) return;
    event.preventDefault();
    event.stopPropagation();
    if (!selectedCells.includes(formatKey)) {
      anchorCellRef.current = formatKey;
      setSelectedCells([formatKey]);
    }
    setActiveCellKey(formatKey);
    setToolbarPos({
      left: Math.min(Math.max(8, event.clientX), window.innerWidth - 380),
      top: Math.min(Math.max(8, event.clientY + 6), window.innerHeight - 56),
    });
  };

  const handleDoubleClickEditableCell = (event, formatKey, element) => {
    if (isBlank || !activeTrip) return;
    const inlineInput = element.querySelector('input');
    if (inlineInput) {
      inlineInput.focus();
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    setToolbarPos(null);

    const beforeContent = activeTrip.operationCellContents?.[formatKey];
    const originalText = element.textContent || '';
    let cancelled = false;
    element.setAttribute('contenteditable', 'true');
    element.focus();

    const handleEditKeyDown = (e) => {
      if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
        e.preventDefault();
        element.blur();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        cancelled = true;
        element.textContent = originalText;
        element.blur();
      }
    };

    const finish = () => {
      element.removeAttribute('contenteditable');
      element.removeEventListener('blur', finish);
      element.removeEventListener('keydown', handleEditKeyDown);
      if (cancelled) return;
      const nextText = element.textContent || '';
      if (nextText !== originalText) {
        updateCellContent(activeTrip.id, formatKey, nextText, beforeContent);
      }
    };
    element.addEventListener('keydown', handleEditKeyDown);
    element.addEventListener('blur', finish);
  };

  const handleApplyFormat = (property, value) => {
    if (!activeTrip || selectedCells.length === 0) return;
    applyCellFormatting(activeTrip.id, selectedCells, property, value);
  };

  const handleToggleFormat = (property) => {
    if (!activeTrip || selectedCells.length === 0) return;
    const current = Boolean(
      activeTrip.operationFormatting?.[activeCellKey]?.[property],
    );
    applyCellFormatting(activeTrip.id, selectedCells, property, !current);
  };

  const handlePrintTrips = useCallback(
    async (targetTrips) => {
      if (!targetTrips || targetTrips.length === 0) {
        showToast('Chưa có biên bản để in. Tải file TRUCK INFO trước.');
        return;
      }
      setToolbarPos(null);
      setPendingToolbarAction(null);
      setSelectedCells([]);
      setActiveCellKey(null);

      flushSync(() => setPrintTrips(targetTrips));

      const container = printContainerRef.current;
      if (container) {
        const imgs = Array.from(container.querySelectorAll('img'));
        await Promise.all(
          imgs.map((img) =>
            img.complete
              ? img.decode?.().catch(() => {})
              : new Promise((resolve) => {
                  img.addEventListener('load', resolve, {once: true});
                  img.addEventListener('error', resolve, {once: true});
                }),
          ),
        );

        // Apply configured @page rules (orientation + margins in inches) dynamically
        const ps = pageSetup || {};
        const isLandscape = ps.orientation === 'landscape';
        const topIn = Number(ps.top) || 0;
        const rightIn = Number(ps.right) || 0;
        const bottomIn = Number(ps.bottom) || 0;
        const leftIn = Number(ps.left) || 0;
        const centerH = ps.centerHorizontally !== false;
        const centerV = Boolean(ps.centerVertically);
        const fitOne = ps.fitToOnePage !== false;

        let pageStyleEl = document.getElementById('deliveryPrintPageStyle');
        if (!pageStyleEl) {
          pageStyleEl = document.createElement('style');
          pageStyleEl.id = 'deliveryPrintPageStyle';
          document.head.appendChild(pageStyleEl);
        }
        pageStyleEl.textContent = `@page { size: A4 ${isLandscape ? 'landscape' : 'portrait'}; margin: ${topIn}in ${rightIn}in ${bottomIn}in ${leftIn}in; }`;

        // Measure each delivery note at its natural 1000px layout width, then
        // scale proportionally with CSS zoom to match Page Setup (fit, margins, center).
        document.body.classList.add('is-measuring-print');
        await new Promise((resolve) =>
          requestAnimationFrame(() => requestAnimationFrame(resolve)),
        );

        const PX_PER_MM = 96 / 25.4;
        const PX_PER_IN = 96;
        const pageW = (isLandscape ? 297 : 210) * PX_PER_MM;
        const pageH = (isLandscape ? 210 : 297) * PX_PER_MM;
        const printableW = Math.max(
          200,
          pageW - (leftIn + rightIn) * PX_PER_IN,
        );
        const printableH = Math.max(
          200,
          pageH - (topIn + bottomIn) * PX_PER_IN,
        );
        const BASE_WIDTH_PX = 1000;
        const TARGET_WIDTH_PX = Math.max(200, printableW - 6);
        const TARGET_HEIGHT_PX = Math.max(200, printableH - 8);

        const pages = Array.from(container.querySelectorAll('.print-page'));
        pages.forEach((pageEl) => {
          pageEl.style.alignItems = centerH ? 'center' : 'flex-start';
          pageEl.style.justifyContent = centerV ? 'center' : 'flex-start';
          pageEl.style.minHeight = centerV
            ? `${Math.floor(TARGET_HEIGHT_PX)}px`
            : '';

          const paper = pageEl.querySelector('.delivery-note-paper');
          if (!paper) return;
          paper.style.width = `${BASE_WIDTH_PX}px`;
          paper.style.marginLeft = centerH ? 'auto' : '0';
          paper.style.marginRight = centerH ? 'auto' : '0';
          paper.style.zoom = '';
          const naturalHeight = paper.getBoundingClientRect().height;
          const scaleW = TARGET_WIDTH_PX / BASE_WIDTH_PX;
          const scaleH =
            fitOne && naturalHeight > 0 ? TARGET_HEIGHT_PX / naturalHeight : 1;
          const scale = Math.max(
            0.35,
            Math.floor(Math.min(scaleW, scaleH, 1) * 100) / 100,
          );
          paper.style.zoom = String(scale);
        });
        document.body.classList.remove('is-measuring-print');
      }

      await new Promise((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(resolve)),
      );

      const cleanup = () => {
        document.body.classList.remove('is-measuring-print');
        document.body.classList.remove('is-printing-delivery');
        setPrintTrips(null);
      };

      document.body.classList.add('is-printing-delivery');
      window.addEventListener('afterprint', cleanup, {once: true});
      try {
        window.print();
      } catch (error) {
        window.removeEventListener('afterprint', cleanup);
        cleanup();
        showToast(
          error instanceof Error ? error.message : 'Không thể mở hộp thoại in.',
        );
      }
    },
    [pageSetup, showToast],
  );

  const handlePrintCurrent = useCallback(() => {
    if (!activeTrip) {
      showToast('Chưa có biên bản để in. Tải file TRUCK INFO trước.');
      return;
    }
    handlePrintTrips([activeTrip]);
  }, [activeTrip, handlePrintTrips, showToast]);

  const handlePrintAll = useCallback(() => {
    if (trips.length === 0) {
      showToast('Chưa có chuyến nào để in.');
      return;
    }
    handlePrintTrips(trips);
  }, [trips, handlePrintTrips, showToast]);

  // Ctrl+P prints only the active delivery note cleanly
  useEffect(() => {
    const handlePrintShortcut = (e) => {
      if (
        (e.ctrlKey || e.metaKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.key.toLowerCase() === 'p'
      ) {
        if (!activeTrip) return;
        e.preventDefault();
        handlePrintCurrent();
      }
    };
    window.addEventListener('keydown', handlePrintShortcut);
    return () => window.removeEventListener('keydown', handlePrintShortcut);
  }, [activeTrip, handlePrintCurrent]);

  const handleExportCurrent = async () => {
    if (!activeTrip) {
      showToast('Chưa có biên bản để xuất. Tải file TRUCK INFO trước.');
      return;
    }
    if (tripDrafts[activeTrip.id]?.dirtyFields?.length > 0) {
      showToast('Hãy lưu thông tin chuyến trước khi xuất biên bản.');
      return;
    }
    try {
      const fileName = await exportTripPaperToXlsx(
        activeTrip,
        paperRef.current,
        pageSetup,
      );
      showToast(
        `Đã xuất biên bản ExcelJS: ${fileName} (Sheet: ${activeTrip.sheetTab})`,
      );
    } catch (error) {
      showToast(
        error instanceof Error
          ? error.message
          : 'Không thể xuất biên bản chuyến này.',
      );
    }
  };

  const handleExportAll = async () => {
    if (trips.length === 0) {
      showToast('Chưa có chuyến nào để xuất.');
      return;
    }
    if (hasUnsavedDrafts) {
      showToast('Hãy lưu các thông tin chuyến đang chỉnh sửa trước khi xuất.');
      return;
    }

    const groupedTrips = new Map();
    trips.forEach((trip) => {
      const groupKey = trip.forwarder.trim().toLowerCase();
      let group = groupedTrips.get(groupKey);
      if (!group) {
        group = {forwarder: trip.forwarder, trips: []};
        groupedTrips.set(groupKey, group);
      }
      group.trips.push(trip);
    });
    const groups = Array.from(groupedTrips.values());

    if (groups.length > 1) {
      const ok = await confirm({
        title: 'Tải nhiều file Excel',
        message: `Sẽ tải ${groups.length} file Excel, mỗi hãng một file. Tiếp tục?`,
        variant: 'info',
        confirmText: 'Tiếp tục tải',
        cancelText: 'Hủy',
      });
      if (!ok) return;
    }

    const exportsList = [];
    try {
      for (const group of groups) {
        const usedNames = new Set();
        const workbook = new ExcelJS.Workbook();
        workbook.creator = 'DeliveryHub';
        workbook.created = new Date();

        for (const trip of group.trips) {
          flushSync(() => setExportingTrip(trip));
          const container = exportStagingRef.current;
          const sourceTable = container?.querySelector('table.dn-table');
          const paperEl = container?.querySelector('.delivery-note-paper');
          if (!sourceTable || !paperEl) {
            throw new Error(
              `Không tìm thấy bảng biên bản của chuyến ${trip.sheetTab}.`,
            );
          }
          const exportedPaper = cloneTripPaperForExport(trip, paperEl);
          const exportedTable = exportedPaper.querySelector('table.dn-table');
          const worksheetName = getUniqueWorksheetName(
            trip.sheetTab,
            usedNames,
          );
          appendTripWorksheet(
            workbook,
            sourceTable,
            exportedTable,
            worksheetName,
            pageSetup,
          );
        }

        const safeForwarder = group.forwarder
          .replace(/[<>:"/\\|?*]/g, '_')
          .replace(/\s+/g, '_');
        exportsList.push({
          fileName: `${safeForwarder}_BBGH.xlsx`,
          workbook,
          sheetCount: group.trips.length,
        });
      }
    } catch (error) {
      console.error('Không thể xuất các biên bản:', error);
      showToast(
        error instanceof Error
          ? `Không thể xuất Excel: ${error.message}`
          : 'Không thể tạo file Excel cho các chuyến.',
      );
      return;
    } finally {
      flushSync(() => setExportingTrip(null));
    }

    try {
      for (const {fileName, workbook} of exportsList) {
        await exportWorkbookBufferAndDownload(workbook, fileName);
      }
    } catch (error) {
      showToast(
        error instanceof Error
          ? `Không thể tải file Excel: ${error.message}`
          : 'Lỗi khi tạo file Excel.',
      );
      return;
    }

    const totalSheets = exportsList.reduce(
      (total, file) => total + file.sheetCount,
      0,
    );
    showToast(
      `Đã xuất ${exportsList.length} file Excel (.xlsx) cho ${totalSheets} chuyến.`,
    );
  };

  const activeDraft = activeTrip ? tripDrafts[activeTrip.id] : null;
  const editorValues = activeTrip
    ? activeDraft
      ? activeDraft.values
      : getTripDetailsValues(activeTrip)
    : {
        date: '',
        time: '',
        plate: '',
        seal: '',
        driver: '',
        phone: '',
        driverId: '',
      };

  const metricValue = getTripMetricValue(previewTrip);
  const metricLabel = getTripMetricLabel(previewTrip);
  const schemaCtx = templateManager?.getSchemaForTrip(previewTrip);
  const familyVersions = schemaCtx?.versions || [];
  const activeFamily = schemaCtx?.family || null;

  return (
    <section
      className="view-section active"
      aria-label="Hệ thống Tạo Biên Bản Giao Hàng Tự Động"
    >
      <div className="workspace-layout">
        <UploadPanel
          truckInputRef={truckInputRef}
          shipmentInputRef={shipmentInputRef}
          truckStatus={truckStatus}
          isImportingTruck={isImportingTruck}
          isImportingShipment={isImportingShipment}
          shipmentFiles={shipmentFiles}
          modelTotals={modelTotals}
          tripsCount={trips.length}
          onTruckUpload={handleTruckInfoUpload}
          onShipmentUpload={handleShipmentFilesUpload}
        />

        <FilterBar
          families={templateManager?.families || []}
          forwarderFilter={forwarderFilter}
          searchKeyword={searchKeyword}
          onSelectForwarder={(fwd) => setForwarderFilter(fwd)}
          onSearchChange={setSearchKeyword}
        />

        <TripCardsGrid
          trips={trips}
          filteredTrips={filteredTrips}
          selectedTripId={activeTrip?.id || selectedTripId}
          forwarderFilter={forwarderFilter}
          families={templateManager?.families || []}
          onSelectTrip={(id) => setSelectedTripId(id)}
        />

        <div className="preview-wrapper">
          <div className="preview-toolbar">
            <div className="sheet-tab-indicator">
              <span>
                Bố cục:{' '}
                <strong id="previewTemplateName">
                  {previewTrip.templateFile}
                </strong>
              </span>
              {activeFamily && familyVersions.length > 0 && (
                <>
                  <Select
                    size="pill"
                    ariaLabel="Chọn phiên bản mẫu biên bản"
                    value={schemaCtx?.selectedVersionId || ''}
                    menuMinWidth={190}
                    options={familyVersions.map((v) => ({
                      value: v.versionId,
                      label: `v${v.version}`,
                      badge:
                        v.versionId === activeFamily.activeVersionId
                          ? 'Đang dùng'
                          : '',
                    }))}
                    onChange={(nextVersionId) => {
                      if (activeTrip) {
                        store.setTripTemplateVersion(
                          activeTrip.id,
                          nextVersionId,
                        );
                      } else {
                        templateManager.setBlankPreviewVersion(
                          activeFamily.familyId,
                          nextVersionId,
                        );
                      }
                    }}
                  />
                  {schemaCtx?.isDraftPreview && (
                    <span className="preview-draft-pill">
                      Đang xem thử nháp
                    </span>
                  )}
                </>
              )}
              <span>&rarr; Sheet mới:</span>
              <span className="excel-sheet-tab" id="previewSheetTab">
                {previewTrip.sheetTab}
              </span>
            </div>

            <div className="preview-toolbar-actions">
              <span style={{fontSize: 12.5, color: 'var(--text-muted)'}}>
                {isBlank
                  ? 'Biên bản trống'
                  : `${previewTrip.rows.length} dòng • Tổng ${metricValue} ${metricLabel}`}
              </span>

              {!isBlank && (
                <button
                  className="btn btn-sm trip-editor-toggle"
                  type="button"
                  aria-expanded={editorOpen}
                  onClick={() => setEditorOpen((prev) => !prev)}
                >
                  {editorOpen
                    ? 'Ẩn thông tin chuyến'
                    : 'Chỉnh thông tin chuyến'}
                </button>
              )}
            </div>
          </div>

          <ReconciliationBar
            trip={previewTrip}
            isBlank={isBlank}
            totalTrips={trips.length}
            onOpenPageSetup={onOpenPageSetup}
            onPrintCurrent={handlePrintCurrent}
            onPrintAll={handlePrintAll}
            onExportCurrent={handleExportCurrent}
            onExportAll={handleExportAll}
          />

          {!isBlank && (
            <TripDetailsEditor
              open={editorOpen}
              values={editorValues}
              hasDirty={Boolean(activeDraft?.dirtyFields?.length)}
              onChangeField={(field, val) =>
                stageTripDetail(activeTrip.id, field, val)
              }
              onSave={() => saveTripDetails(activeTrip.id)}
            />
          )}

          <DeliveryNotePaper
            ref={paperRef}
            trip={previewTrip}
            layoutOverride={schemaCtx?.renderLayout || null}
            defaultSignature={store.defaultSignature}
            selectedCells={selectedCells}
            onSelectCell={handleSelectCell}
            onFocusEditableCell={handleFocusEditableCell}
            onContextMenuCell={handleContextMenuCell}
            onDoubleClickEditableCell={handleDoubleClickEditableCell}
            onUpdateTripField={(field, val) => {
              if (!activeTrip) return;
              updateTripField(activeTrip.id, field, val);
            }}
            onCommitTripFieldHistory={(field, before, after) => {
              if (!activeTrip) return;
              recordTripFieldHistory(activeTrip.id, field, before, after);
            }}
            onOpenSignature={() => {
              if (!activeTrip) {
                showToast('Tải file TRUCK INFO trước khi ký xác nhận.');
                return;
              }
              onOpenSignature(activeTrip.id);
            }}
          />

          <ExcelMiniToolbar
            position={toolbarPos}
            format={
              activeTrip && activeCellKey
                ? activeTrip.operationFormatting?.[activeCellKey]
                : undefined
            }
            pendingAction={pendingToolbarAction}
            onActionHandled={clearPendingToolbarAction}
            onApplyFormat={handleApplyFormat}
            onToggleFormat={handleToggleFormat}
            onClose={closeToolbar}
          />
        </div>
      </div>

      {/* Off-screen staging area for multi-sheet XLSX export */}
      {exportingTrip && (
        <div
          ref={exportStagingRef}
          aria-hidden="true"
          style={{
            position: 'fixed',
            left: '-9999px',
            top: 0,
            width: '1100px',
            pointerEvents: 'none',
            opacity: 0,
          }}
        >
          <DeliveryNotePaper
            trip={exportingTrip}
            layoutOverride={
              templateManager?.getSchemaForTrip(exportingTrip)?.renderLayout ||
              null
            }
            defaultSignature={store.defaultSignature}
            selectedCells={[]}
          />
        </div>
      )}

      {/* Print-only portal rendered straight into document.body */}
      {printTrips &&
        createPortal(
          <div className="print-only-container" ref={printContainerRef}>
            {printTrips.map((trip) => (
              <div className="print-page" key={trip.id}>
                <DeliveryNotePaper
                  trip={trip}
                  layoutOverride={
                    templateManager?.getSchemaForTrip(trip)?.renderLayout ||
                    null
                  }
                  defaultSignature={store.defaultSignature}
                  selectedCells={[]}
                />
              </div>
            ))}
          </div>,
          document.body,
        )}
    </section>
  );
}
