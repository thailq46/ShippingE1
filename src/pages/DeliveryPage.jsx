import {useCallback, useEffect, useRef, useState} from 'react';
import {flushSync} from 'react-dom';
import {DeliveryNotePaper} from '../components/delivery/DeliveryNotePaper';
import {ExcelMiniToolbar} from '../components/delivery/ExcelMiniToolbar';
import {FilterBar} from '../components/delivery/FilterBar';
import {ReconciliationBar} from '../components/delivery/ReconciliationBar';
import {TripCardsGrid} from '../components/delivery/TripCardsGrid';
import {TripDetailsEditor} from '../components/delivery/TripDetailsEditor';
import {UploadPanel} from '../components/delivery/UploadPanel';
import {
  cloneTripPaperForExport,
  createSpreadsheetWorksheetXml,
  createXlsxWorkbookData,
  exportTripPaperToXls,
  getUniqueWorksheetName,
} from '../services/excelExporter';
import {getTripMetricLabel, getTripMetricValue} from '../utils/tripMetrics';

export function DeliveryPage({
  store,
  templateManager,
  truckInputRef,
  shipmentInputRef,
  onOpenSignature,
  showToast,
}) {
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
    truckStatus,
    isImportingTruck,
    modelTotals,
    tripDrafts,
    hasUnsavedDrafts,
    handleTruckInfoUpload,
    handleShipmentFilesUpload,
    getTripDetailsValues,
    stageTripDetail,
    saveTripDetails,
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
  const [exportingTrip, setExportingTrip] = useState(null);
  const anchorCellRef = useRef(null);

  const closeToolbar = useCallback(() => {
    setToolbarPos(null);
  }, []);

  useEffect(() => {
    setEditorOpen(false);
    setSelectedCells([]);
    setActiveCellKey(null);
    setToolbarPos(null);
  }, [activeTrip?.id]);

  // Global outside click + Ctrl+Z undo + scroll hide toolbar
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
      setSelectedCells([]);
      setActiveCellKey(null);
    };

    const handleKeyDown = (e) => {
      if (
        (e.ctrlKey || e.metaKey) &&
        !e.shiftKey &&
        e.key.toLowerCase() === 'z' &&
        activeTrip &&
        !e.target.matches?.('input, textarea, [contenteditable="true"]')
      ) {
        if (undoLastOperationEdit(activeTrip.id)) {
          e.preventDefault();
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
  }, [activeTrip, undoLastOperationEdit]);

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
    if (element.querySelector('input')) return;
    event.preventDefault();
    event.stopPropagation();
    setToolbarPos(null);

    const beforeContent = activeTrip.operationCellContents?.[formatKey];
    const originalText = element.textContent || '';
    element.setAttribute('contenteditable', 'true');
    element.focus();

    const finish = () => {
      element.removeAttribute('contenteditable');
      element.removeEventListener('blur', finish);
      const nextText = element.textContent || '';
      if (nextText !== originalText) {
        updateCellContent(activeTrip.id, formatKey, nextText, beforeContent);
      }
    };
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

  const handleExportCurrent = () => {
    if (!activeTrip) {
      showToast('Chưa có biên bản để xuất. Tải file TRUCK INFO trước.');
      return;
    }
    if (tripDrafts[activeTrip.id]?.dirtyFields?.length > 0) {
      showToast('Hãy lưu thông tin chuyến trước khi xuất biên bản.');
      return;
    }
    try {
      const fileName = exportTripPaperToXls(activeTrip, paperRef.current);
      showToast(
        `Đã xuất biên bản: ${fileName} (Sheet: ${activeTrip.sheetTab})`,
      );
    } catch (error) {
      showToast(
        error instanceof Error
          ? error.message
          : 'Không thể xuất biên bản chuyến này.',
      );
    }
  };

  const handleExportAll = () => {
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

    if (
      groups.length > 1 &&
      !window.confirm(
        `Sẽ tải ${groups.length} file Excel, mỗi hãng một file. Tiếp tục?`,
      )
    ) {
      return;
    }

    const exportsList = [];
    try {
      groups.forEach((group) => {
        const usedNames = new Set();
        const styleRegistry = {byKey: new Map(), styles: []};
        const worksheetsXml = [];

        group.trips.forEach((trip) => {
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
          worksheetsXml.push(
            createSpreadsheetWorksheetXml(
              sourceTable,
              exportedTable,
              worksheetName,
              styleRegistry,
            ),
          );
        });

        const safeForwarder = group.forwarder
          .replace(/[<>:"/\\|?*]/g, '_')
          .replace(/\s+/g, '_');
        exportsList.push({
          fileName: `${safeForwarder}_BBGH.xlsx`,
          fileData: createXlsxWorkbookData(worksheetsXml, styleRegistry),
          sheetCount: group.trips.length,
        });
      });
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

    exportsList.forEach(({fileName, fileData}) => {
      const blob = new Blob([fileData], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = fileName;
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    });

    const totalSheets = exportsList.reduce(
      (total, file) => total + file.sheetCount,
      0,
    );
    showToast(
      `Đã xuất ${exportsList.length} file Excel cho ${totalSheets} chuyến.`,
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
                  <select
                    className="preview-version-select"
                    aria-label="Chọn phiên bản mẫu biên bản"
                    value={schemaCtx?.selectedVersionId || ''}
                    onChange={(e) => {
                      const nextVersionId = e.target.value;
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
                  >
                    {familyVersions.map((v) => (
                      <option key={v.versionId} value={v.versionId}>
                        v{v.version}
                        {v.versionId === activeFamily.activeVersionId
                          ? ' · Đang dùng'
                          : ''}
                      </option>
                    ))}
                  </select>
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
            selectedCells={selectedCells}
            onSelectCell={handleSelectCell}
            onContextMenuCell={handleContextMenuCell}
            onDoubleClickEditableCell={handleDoubleClickEditableCell}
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
            selectedCells={[]}
          />
        </div>
      )}
    </section>
  );
}
