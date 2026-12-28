import ExcelJS from 'exceljs';

function rgbStringToArgb(value) {
  const str = String(value || '').trim();
  if (!str) return null;
  const hexMatch = str.match(/^#([0-9a-f]{6})$/i);
  if (hexMatch) return `FF${hexMatch[1].toUpperCase()}`;
  const rgbMatch = str.match(/rgba?\(([^)]+)\)/i);
  if (!rgbMatch) return null;
  const parts = rgbMatch[1].split(',').map((p) => Number(p.trim()));
  if (parts.length >= 4 && parts[3] === 0) return null;
  if (parts.slice(0, 3).some((n) => !Number.isFinite(n))) return null;
  const hex = parts
    .slice(0, 3)
    .map((n) =>
      Math.max(0, Math.min(255, Math.round(n)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();
  return `FF${hex}`;
}

function cssBorderToExcel(computed, side) {
  const style = computed[`border${side}Style`];
  const width = Number.parseFloat(computed[`border${side}Width`]);
  const color = rgbStringToArgb(computed[`border${side}Color`]);
  if (!color || !Number.isFinite(width) || width <= 0 || style === 'none') {
    return undefined;
  }
  let excelStyle = 'thin';
  if (style === 'double') excelStyle = 'double';
  else if (style === 'dashed') excelStyle = 'dashed';
  else if (style === 'dotted') excelStyle = 'dotted';
  else if (width >= 2) excelStyle = 'medium';
  return {style: excelStyle, color: {argb: color}};
}

function readCellText(cell) {
  const copy = cell.cloneNode(true);
  copy.querySelectorAll('br').forEach((br) => {
    br.replaceWith(document.createTextNode('\n'));
  });
  return copy.textContent
    .replace(/\u00a0/g, ' ')
    .replace(/[ \t]*\r?\n[ \t]*/g, '\n')
    .replace(/\n{2,}/g, '\n')
    .trim();
}

function cloneTripPaperForExport(trip, paperElement) {
  const source = paperElement || document.getElementById('deliveryNotePaper');
  const exportedPaper = source.cloneNode(true);
  exportedPaper.querySelectorAll('[data-format-key]').forEach((cell) => {
    cell.classList.remove('dn-operation-cell-selected');
    cell.removeAttribute('data-format-key');
    cell.removeAttribute('data-operation-col');
    cell.removeAttribute('data-operation-colspan');
    cell.removeAttribute('title');
    cell.removeAttribute('onclick');
  });
  exportedPaper.querySelectorAll('.dn-inline-input').forEach((input) => {
    const field = input.dataset.tripField;
    const value =
      field === 'date'
        ? trip.dateStr
        : field === 'time'
          ? trip.timeStr
          : trip[field];
    input.replaceWith(document.createTextNode(value || ''));
  });
  return exportedPaper;
}

export function getUniqueWorksheetName(name, usedNames) {
  const cleaned = String(name || 'Sheet')
    .replace(/[\\/?*[\]:]/g, ' ')
    .trim()
    .slice(0, 31) || 'Sheet';
  let candidate = cleaned;
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = ` (${counter})`;
    candidate = `${cleaned.slice(0, 31 - suffix.length)}${suffix}`;
    counter += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function flattenTableRows(sourceTable, exportedTable) {
  const result = [];
  const walk = (srcTable, expTable) => {
    const srcRows = Array.from(srcTable.rows);
    const expRows = Array.from(expTable.rows);
    srcRows.forEach((srcRow, rIdx) => {
      const expRow = expRows[rIdx];
      if (!expRow) return;
      const srcCells = Array.from(srcRow.cells);
      const expCells = Array.from(expRow.cells);

      // Expand wrapper rows that host a nested table (info block, operation block, signature table)
      if (srcCells.length === 1) {
        const nestedSrc = srcCells[0].querySelector(':scope > table, :scope > div > table');
        const nestedExp = expCells[0]?.querySelector(':scope > table, :scope > div > table');
        if (nestedSrc && nestedExp) {
          walk(nestedSrc, nestedExp);
          return;
        }
      }

      result.push({
        sourceRow: srcRow,
        sourceCells: srcCells,
        exportedCells: expCells,
      });
    });
  };
  walk(sourceTable, exportedTable);
  return result;
}

function resolveTotalColumns(sourceTable) {
  const cols = sourceTable.querySelectorAll(':scope > colgroup > col');
  if (cols.length > 0) return cols.length;
  let maxCols = 0;
  Array.from(sourceTable.rows).forEach((row) => {
    let sum = 0;
    Array.from(row.cells).forEach((cell) => {
      sum += cell.colSpan || 1;
    });
    if (sum > maxCols) maxCols = sum;
  });
  return Math.max(1, maxCols);
}

function applyCellStyleFromDom(excelCell, domCell, containerCell = domCell) {
  const cs = window.getComputedStyle(domCell);
  const ccs =
    containerCell === domCell ? cs : window.getComputedStyle(containerCell);

  const fontSizePx = Number.parseFloat(cs.fontSize);
  const fontSizePt = Number.isFinite(fontSizePx)
    ? Math.max(8, Math.round(fontSizePx * 0.75 * 10) / 10)
    : 10;
  const fontFamilyRaw = String(cs.fontFamily || 'Times New Roman')
    .split(',')[0]
    .replace(/["']/g, '')
    .trim();
  const fontColor = rgbStringToArgb(cs.color) || 'FF000000';
  const fontWeight = Number.parseInt(cs.fontWeight, 10);
  const isBold =
    cs.fontWeight === 'bold' || (Number.isFinite(fontWeight) && fontWeight >= 600);
  const isItalic = cs.fontStyle === 'italic';
  const isUnderline = String(cs.textDecorationLine || '').includes('underline');

  excelCell.font = {
    name: fontFamilyRaw || 'Times New Roman',
    size: fontSizePt,
    bold: isBold,
    italic: isItalic,
    underline: isUnderline,
    color: {argb: fontColor},
  };

  const bgArgb =
    rgbStringToArgb(cs.backgroundColor) || rgbStringToArgb(ccs.backgroundColor);
  if (bgArgb && bgArgb !== 'FFFFFFFF') {
    excelCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {argb: bgArgb},
    };
  }

  let horizontal = 'left';
  if (cs.textAlign === 'center') horizontal = 'center';
  else if (cs.textAlign === 'right' || cs.textAlign === 'end') horizontal = 'right';

  let vertical = 'middle';
  if (ccs.verticalAlign === 'top') vertical = 'top';
  else if (ccs.verticalAlign === 'bottom') vertical = 'bottom';

  excelCell.alignment = {
    horizontal,
    vertical,
    wrapText: true,
  };

  const border = {
    top: cssBorderToExcel(ccs, 'Top'),
    bottom: cssBorderToExcel(ccs, 'Bottom'),
    left: cssBorderToExcel(ccs, 'Left'),
    right: cssBorderToExcel(ccs, 'Right'),
  };
  if (border.top || border.bottom || border.left || border.right) {
    excelCell.border = border;
  }
}

export function appendTripWorksheet(
  workbook,
  sourceTable,
  exportedTable,
  sheetName,
) {
  const ws = workbook.addWorksheet(sheetName, {
    pageSetup: {
      paperSize: 9, // A4
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: {
        left: 0.25,
        right: 0.25,
        top: 0.4,
        bottom: 0.4,
        header: 0.2,
        footer: 0.2,
      },
    },
  });

  const totalCols = resolveTotalColumns(sourceTable);
  const colElements = Array.from(
    sourceTable.querySelectorAll(':scope > colgroup > col'),
  );
  const widthPercents = colElements.map((col) => {
    const m = String(col.style.width || '').match(/([\d.]+)%/);
    return m ? Number(m[1]) : 100 / totalCols;
  });
  const totalWidthUnits = 138;
  ws.columns = Array.from({length: totalCols}, (_, idx) => {
    const pct = widthPercents[idx] ?? 100 / totalCols;
    return {width: Math.max(6, Math.round((pct / 100) * totalWidthUnits * 10) / 10)};
  });

  const rows = flattenTableRows(sourceTable, exportedTable);
  const occupied = new Set(); // `${r}:${c}` 1-indexed

  let excelRowIdx = 1;
  rows.forEach(({sourceRow, sourceCells, exportedCells}) => {
    // Compute column span allocation for nested tables (e.g., 4-col op/signature table inside totalCols)
    const rawSpanSum = sourceCells.reduce((s, cell) => s + (cell.colSpan || 1), 0);
    const scaleFactor =
      rawSpanSum > 0 && rawSpanSum !== totalCols ? totalCols / rawSpanSum : 1;

    let colCursor = 1;
    let allocated = 0;

    // Special split for the top header title + gate box row
    const titleCellIdx = sourceCells.findIndex((c) =>
      c.classList.contains('dn-header-title'),
    );
    if (titleCellIdx >= 0 && sourceCells.length === 2) {
      const gateCellIdx = titleCellIdx === 0 ? 1 : 0;
      const titleParts = ['.dn-fwd-name', '.dn-doc-name', '.dn-doc-sub']
        .map((sel) => ({
          src: sourceCells[titleCellIdx].querySelector(sel),
          exp: exportedCells[titleCellIdx].querySelector(sel),
        }))
        .filter((p) => p.src && p.exp);
      const gateLines = readCellText(exportedCells[gateCellIdx])
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean);
      const lineCount = Math.max(titleParts.length, gateLines.length, 1);

      const titleColSpan = Math.max(1, totalCols - 2);
      const startRow = excelRowIdx;

      for (let i = 0; i < lineCount; i += 1) {
        const row = ws.getRow(startRow + i);
        const tCell = row.getCell(1);
        const tPart = titleParts[i];
        tCell.value = tPart ? readCellText(tPart.exp) : '';
        applyCellStyleFromDom(
          tCell,
          tPart ? tPart.src : sourceCells[titleCellIdx],
          sourceCells[titleCellIdx],
        );
        // Clean interior horizontal lines of the header title block
        tCell.border = {
          top: i === 0 ? {style: 'medium', color: {argb: 'FF000000'}} : undefined,
          bottom:
            i === lineCount - 1
              ? {style: 'thin', color: {argb: 'FF000000'}}
              : undefined,
          left: {style: 'medium', color: {argb: 'FF000000'}},
          right: {style: 'thin', color: {argb: 'FF000000'}},
        };
        if (titleColSpan > 1) {
          ws.mergeCells(startRow + i, 1, startRow + i, titleColSpan);
        }

        const gStart = titleColSpan + 1;
        const gCell = row.getCell(gStart);
        gCell.value = gateLines[i] || '';
        applyCellStyleFromDom(
          gCell,
          i === 0
            ? sourceCells[gateCellIdx].querySelector('strong') ||
                sourceCells[gateCellIdx]
            : sourceCells[gateCellIdx],
          sourceCells[gateCellIdx],
        );
        gCell.alignment = {
          horizontal: 'left',
          vertical: 'middle',
          wrapText: true,
        };
        gCell.border = {
          top: i === 0 ? {style: 'medium', color: {argb: 'FF000000'}} : undefined,
          bottom:
            i === lineCount - 1
              ? {style: 'thin', color: {argb: 'FF000000'}}
              : undefined,
          left: {style: 'thin', color: {argb: 'FF000000'}},
          right: {style: 'medium', color: {argb: 'FF000000'}},
        };
        if (totalCols > gStart) {
          ws.mergeCells(startRow + i, gStart, startRow + i, totalCols);
        }
        row.height = i === 0 ? 28 : 19;
      }
      excelRowIdx += lineCount;
      return;
    }

    const row = ws.getRow(excelRowIdx);
    const srcHeight = Number.parseFloat(window.getComputedStyle(sourceRow).height);
    if (Number.isFinite(srcHeight) && srcHeight > 0) {
      row.height = Math.max(18, Math.round(srcHeight * 0.78 * 10) / 10);
    }

    sourceCells.forEach((srcCell, cIdx) => {
      while (occupied.has(`${excelRowIdx}:${colCursor}`) && colCursor <= totalCols) {
        colCursor += 1;
      }
      if (colCursor > totalCols) return;

      const isLast = cIdx === sourceCells.length - 1;
      const rawSpan = srcCell.colSpan || 1;
      const span =
        scaleFactor === 1
          ? Math.min(rawSpan, totalCols - colCursor + 1)
          : isLast
            ? Math.max(1, totalCols - allocated)
            : Math.max(1, Math.round(rawSpan * scaleFactor));

      const rSpan = Math.max(1, srcCell.rowSpan || 1);
      const endCol = Math.min(totalCols, colCursor + span - 1);
      const endRow = excelRowIdx + rSpan - 1;

      const expCell = exportedCells[cIdx] || srcCell;
      const targetCell = row.getCell(colCursor);

      const sigImg = expCell.querySelector('.dn-signature-image');
      if (sigImg && sigImg.src.startsWith('data:image/png;base64,')) {
        const base64 = sigImg.src.split(',')[1];
        const imageId = workbook.addImage({
          base64,
          extension: 'png',
        });
        ws.addImage(imageId, {
          tl: {col: colCursor - 1 + 0.08, row: excelRowIdx - 1 + 0.12},
          ext: {width: 140, height: 52},
        });
        targetCell.value = '';
      } else {
        targetCell.value = readCellText(expCell);
      }

      applyCellStyleFromDom(targetCell, srcCell, srcCell);

      if (endCol > colCursor || endRow > excelRowIdx) {
        ws.mergeCells(excelRowIdx, colCursor, endRow, endCol);
        for (let r = excelRowIdx; r <= endRow; r += 1) {
          for (let c = colCursor; c <= endCol; c += 1) {
            if (r !== excelRowIdx || c !== colCursor) {
              occupied.add(`${r}:${c}`);
            }
          }
        }
      }

      allocated += endCol - colCursor + 1;
      colCursor = endCol + 1;
    });

    excelRowIdx += 1;
  });

  return ws;
}

function triggerDownload(buffer, fileName) {
  const blob = new Blob([buffer], {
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
}

export async function exportTripPaperToXlsx(trip, paperElement) {
  if (!trip || !paperElement) {
    throw new Error('Không tìm thấy biên bản để xuất.');
  }
  const sourceTable = paperElement.querySelector('table.dn-table');
  const exportedPaper = cloneTripPaperForExport(trip, paperElement);
  const exportedTable = exportedPaper.querySelector('table.dn-table');
  if (!sourceTable || !exportedTable) {
    throw new Error('Không tìm thấy bảng biên bản hợp lệ để xuất.');
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'DeliveryHub';
  workbook.created = new Date();
  const sheetName = getUniqueWorksheetName(trip.sheetTab || 'BBGH', new Set());
  appendTripWorksheet(workbook, sourceTable, exportedTable, sheetName);

  const safeForwarder = trip.forwarder
    .replace(/[<>:"/\\|?*]/g, '_')
    .replace(/\s+/g, '_');
  const safeTab = String(trip.sheetTab || 'BBGH')
    .replace(/[<>:"/\\|?*]/g, '_')
    .replace(/\s+/g, '_');
  const fileName = `${safeForwarder}_BBGH_${safeTab}.xlsx`;

  const buffer = await workbook.xlsx.writeBuffer();
  triggerDownload(buffer, fileName);
  return fileName;
}

export async function exportWorkbookBufferAndDownload(workbook, fileName) {
  const buffer = await workbook.xlsx.writeBuffer();
  triggerDownload(buffer, fileName);
  return fileName;
}

export {ExcelJS, cloneTripPaperForExport};
