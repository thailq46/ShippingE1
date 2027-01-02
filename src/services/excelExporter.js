import ExcelJS from 'exceljs';
import {DEFAULT_PAGE_SETUP} from '../constants/storageKeys';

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
  const cleaned =
    String(name || 'Sheet')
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
  const walk = (srcTable, expTable, isNested, nestedMeta = null) => {
    const srcRows = Array.from(srcTable.rows);
    const expRows = Array.from(expTable.rows);
    srcRows.forEach((srcRow, rIdx) => {
      const expRow = expRows[rIdx];
      if (!expRow) return;
      const srcCells = Array.from(srcRow.cells);
      const expCells = Array.from(expRow.cells);

      // Expand wrapper rows that host a nested table (info block, operation block, signature table)
      if (srcCells.length === 1) {
        const nestedSrc = srcCells[0].querySelector(
          ':scope > table, :scope > div > table',
        );
        const nestedExp = expCells[0]?.querySelector(
          ':scope > table, :scope > div > table',
        );
        if (nestedSrc && nestedExp) {
          const isSignature =
            nestedSrc.classList.contains('dn-signature-table');
          const nestedColCount = resolveTotalColumns(nestedSrc);
          const nestedColEls = Array.from(
            nestedSrc.querySelectorAll(':scope > colgroup > col'),
          );
          const nestedPercents = nestedColEls.map((col) => {
            const m = String(col.style.width || '').match(/([\d.]+)%/);
            return m ? Number(m[1]) : 100 / nestedColCount;
          });
          walk(nestedSrc, nestedExp, true, {
            nestedColCount,
            nestedPercents:
              nestedPercents.length === nestedColCount ? nestedPercents : null,
            drawOuterBox: !isSignature,
          });
          return;
        }
      }

      result.push({
        sourceRow: srcRow,
        sourceCells: srcCells,
        exportedCells: expCells,
        isNested,
        nestedMeta,
        isNestedFirst: isNested && rIdx === 0,
        isNestedLast: isNested && rIdx === srcRows.length - 1,
      });
    });
  };
  walk(sourceTable, exportedTable, false, null);
  return result;
}

function computeNestedColBoundaries(nestedMeta, outerWidthPercents) {
  const totalCols = outerWidthPercents.length;
  const nestedCols = nestedMeta?.nestedColCount || totalCols;
  if (nestedCols <= 0 || nestedCols === totalCols) {
    return Array.from({length: totalCols + 1}, (_, i) => i);
  }
  if (nestedCols > totalCols) return null;

  const outerSum = outerWidthPercents.reduce((s, w) => s + w, 0) || 100;
  const outerCum = [0];
  let acc = 0;
  for (let i = 0; i < totalCols; i += 1) {
    acc += (outerWidthPercents[i] / outerSum) * 100;
    outerCum.push(acc);
  }

  const nestedRaw =
    nestedMeta?.nestedPercents ||
    Array.from({length: nestedCols}, () => 100 / nestedCols);
  const nestedSum = nestedRaw.reduce((s, w) => s + w, 0) || 100;
  const nestedCum = [0];
  acc = 0;
  for (let i = 0; i < nestedCols; i += 1) {
    acc += (nestedRaw[i] / nestedSum) * 100;
    nestedCum.push(acc);
  }

  // Pick strictly increasing outer-column boundaries closest to each nested boundary
  const boundaries = [0];
  for (let i = 1; i < nestedCols; i += 1) {
    const target = nestedCum[i];
    const minIdx = boundaries[i - 1] + 1;
    const maxIdx = totalCols - (nestedCols - i);
    let bestIdx = minIdx;
    let bestDiff = Math.abs(outerCum[minIdx] - target);
    for (let idx = minIdx + 1; idx <= maxIdx; idx += 1) {
      const diff = Math.abs(outerCum[idx] - target);
      if (diff < bestDiff) {
        bestDiff = diff;
        bestIdx = idx;
      }
    }
    boundaries.push(bestIdx);
  }
  boundaries.push(totalCols);
  return boundaries;
}

function estimateWrappedLines(text, spanWidthChars, fontSizePt, isBold) {
  const raw = String(text || '');
  if (!raw.trim()) return 1;
  const effectiveChars = Math.max(
    6,
    Math.floor(
      spanWidthChars *
        0.96 *
        (9.5 / Math.max(7, fontSizePt)) *
        (isBold ? 0.92 : 1),
    ),
  );
  return raw.split('\n').reduce((totalLines, paragraph) => {
    const trimmed = paragraph.trim();
    if (!trimmed) return totalLines + 1;
    const words = trimmed.split(/\s+/);
    let lines = 1;
    let currentLen = 0;
    for (const word of words) {
      if (currentLen === 0) {
        if (word.length > effectiveChars) {
          lines += Math.ceil(word.length / effectiveChars) - 1;
          currentLen = word.length % effectiveChars || effectiveChars;
        } else {
          currentLen = word.length;
        }
      } else if (currentLen + 1 + word.length <= effectiveChars) {
        currentLen += 1 + word.length;
      } else {
        lines += 1;
        if (word.length > effectiveChars) {
          lines += Math.ceil(word.length / effectiveChars) - 1;
          currentLen = word.length % effectiveChars || effectiveChars;
        } else {
          currentLen = word.length;
        }
      }
    }
    return totalLines + lines;
  }, 0);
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
    cs.fontWeight === 'bold' ||
    (Number.isFinite(fontWeight) && fontWeight >= 600);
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
  else if (cs.textAlign === 'right' || cs.textAlign === 'end')
    horizontal = 'right';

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
  pageSetupConfig,
) {
  const ps = {...DEFAULT_PAGE_SETUP, ...(pageSetupConfig || {})};
  const ws = workbook.addWorksheet(sheetName, {
    pageSetup: {
      paperSize: 9, // A4
      orientation: ps.orientation === 'landscape' ? 'landscape' : 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: ps.fitToOnePage ? 1 : 0,
      horizontalCentered: Boolean(ps.centerHorizontally),
      verticalCentered: Boolean(ps.centerVertically),
      margins: {
        left: Number(ps.left) || 0,
        right: Number(ps.right) || 0,
        top: Number(ps.top) || 0,
        bottom: Number(ps.bottom) || 0,
        header: Number(ps.header) || 0,
        footer: Number(ps.footer) || 0,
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
  const totalWidthUnits = 148;
  const colWidths = Array.from({length: totalCols}, (_, idx) => {
    const pct = widthPercents[idx] ?? 100 / totalCols;
    const sumPct = widthPercents.reduce((s, w) => s + w, 0) || 100;
    return Math.max(7, Math.round((pct / sumPct) * totalWidthUnits * 10) / 10);
  });
  ws.columns = colWidths.map((width) => ({width}));

  const rows = flattenTableRows(sourceTable, exportedTable);
  const occupied = new Set(); // `${r}:${c}` 1-indexed
  const blackThin = {style: 'thin', color: {argb: 'FF000000'}};
  const blackMedium = {style: 'medium', color: {argb: 'FF000000'}};

  let excelRowIdx = 1;
  rows.forEach(
    ({
      sourceRow,
      sourceCells,
      exportedCells,
      isNested,
      nestedMeta,
      isNestedFirst,
      isNestedLast,
    }) => {
      // Only map/scale spans for nested tables (e.g., 4-col op/signature table inside totalCols).
      // Outer rows already use totalCols coordinates and may have fewer cells due to rowSpan above.
      const nestedBoundaries = isNested
        ? computeNestedColBoundaries(nestedMeta, widthPercents)
        : null;
      const rawSpanSum = sourceCells.reduce(
        (s, cell) => s + (cell.colSpan || 1),
        0,
      );
      const scaleFactor =
        isNested &&
        !nestedBoundaries &&
        rawSpanSum > 0 &&
        rawSpanSum !== totalCols
          ? totalCols / rawSpanSum
          : 1;

      let colCursor = 1;
      let nestedColCursor = 0;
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
          tCell.border = {
            top: i === 0 ? blackMedium : undefined,
            bottom: i === lineCount - 1 ? blackThin : undefined,
            left: blackMedium,
            right: blackThin,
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
            top: i === 0 ? blackMedium : undefined,
            bottom: i === lineCount - 1 ? blackThin : undefined,
            left: blackThin,
            right: blackMedium,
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
      const srcHeight = Number.parseFloat(
        window.getComputedStyle(sourceRow).height,
      );
      let minRowHeight =
        Number.isFinite(srcHeight) && srcHeight > 0
          ? Math.max(19, Math.round(srcHeight * 0.78 * 10) / 10)
          : 19;

      sourceCells.forEach((srcCell, cIdx) => {
        while (
          occupied.has(`${excelRowIdx}:${colCursor}`) &&
          colCursor <= totalCols
        ) {
          colCursor += 1;
        }
        if (colCursor > totalCols) return;

        const isLast = cIdx === sourceCells.length - 1;
        const rawSpan = srcCell.colSpan || 1;
        let span;
        if (nestedBoundaries) {
          const nextNestedCursor = Math.min(
            nestedBoundaries.length - 1,
            nestedColCursor + rawSpan,
          );
          const startOuter = nestedBoundaries[nestedColCursor];
          const endOuter = isLast
            ? totalCols
            : nestedBoundaries[nextNestedCursor];
          colCursor = startOuter + 1;
          span = Math.max(1, endOuter - startOuter);
          nestedColCursor = nextNestedCursor;
        } else if (scaleFactor === 1) {
          span = Math.min(rawSpan, totalCols - colCursor + 1);
        } else {
          span = isLast
            ? Math.max(1, totalCols - allocated)
            : Math.max(1, Math.round(rawSpan * scaleFactor));
        }

        const rSpan = Math.max(1, srcCell.rowSpan || 1);
        let endCol = Math.min(totalCols, colCursor + span - 1);
        for (let c = colCursor + 1; c <= endCol; c += 1) {
          if (occupied.has(`${excelRowIdx}:${c}`)) {
            endCol = c - 1;
            break;
          }
        }
        const endRow = excelRowIdx + rSpan - 1;

        const expCell = exportedCells[cIdx] || srcCell;
        const targetCell = row.getCell(colCursor);

        const sigImg = expCell.querySelector('.dn-signature-image');
        let cellText = '';
        if (sigImg && sigImg.src.startsWith('data:image/png;base64,')) {
          const base64 = sigImg.src.split(',')[1];
          const imageId = workbook.addImage({
            base64,
            extension: 'png',
          });
          ws.addImage(imageId, {
            tl: {col: colCursor - 1 + 0.08, row: excelRowIdx - 1 + 0.12},
            ext: {width: 170, height: 68},
          });
          targetCell.value = '';
          minRowHeight = Math.max(minRowHeight, 92);
        } else {
          cellText = readCellText(expCell);
          targetCell.value = cellText;
        }

        applyCellStyleFromDom(targetCell, srcCell, srcCell);

        // Preserve box borders around nested info/operation tables and outer edges
        const mergedBorder = {...(targetCell.border || {})};
        if (nestedMeta?.drawOuterBox) {
          if (isNestedFirst && !mergedBorder.top) mergedBorder.top = blackThin;
          if (isNestedLast && !mergedBorder.bottom)
            mergedBorder.bottom = blackThin;
        }
        if (colCursor === 1) mergedBorder.left = blackMedium;
        if (endCol === totalCols) mergedBorder.right = blackMedium;
        if (Object.keys(mergedBorder).length > 0) {
          targetCell.border = mergedBorder;
        }

        // Compute wrapped text height for single-row cells so text is never clipped
        if (rSpan === 1 && cellText) {
          const spanWidth = colWidths
            .slice(colCursor - 1, endCol)
            .reduce((s, w) => s + w, 0);
          const fontSizePt = targetCell.font?.size || 9;
          const isBold = Boolean(targetCell.font?.bold);
          const lineCount = estimateWrappedLines(
            cellText,
            spanWidth,
            fontSizePt,
            isBold,
          );
          const estimatedPt = Math.round(lineCount * (fontSizePt * 1.42) + 8);
          minRowHeight = Math.max(minRowHeight, estimatedPt);
        }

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

      row.height = minRowHeight;
      excelRowIdx += 1;
    },
  );

  // Enforce bottom outer medium border across the final row
  const lastRowIdx = excelRowIdx - 1;
  if (lastRowIdx >= 1) {
    const visitedMasters = new Set();
    for (let c = 1; c <= totalCols; c += 1) {
      const cell = ws.getRow(lastRowIdx).getCell(c);
      const master = cell.master || cell;
      if (visitedMasters.has(master.address)) continue;
      visitedMasters.add(master.address);
      master.border = {
        ...(master.border || {}),
        bottom: blackMedium,
      };
    }
  }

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

export async function exportTripPaperToXlsx(
  trip,
  paperElement,
  pageSetupConfig,
) {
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
  workbook.creator = 'SHIPPING G-E1 WH';
  workbook.created = new Date();
  const sheetName = getUniqueWorksheetName(trip.sheetTab || 'BBGH', new Set());
  appendTripWorksheet(
    workbook,
    sourceTable,
    exportedTable,
    sheetName,
    pageSetupConfig,
  );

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

export {cloneTripPaperForExport, ExcelJS};
