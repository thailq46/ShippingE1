// Extracted from legacy script.js — pure ES module Excel/XLSX exporter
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

function getExportCellText(cell) {
  const signatureImage = cell.querySelector('.dn-signature-image');
  if (
    signatureImage &&
    signatureImage.src.startsWith('data:image/png;base64,')
  ) {
    return `__DELIVERY_SIGNATURE__${signatureImage.src}`;
  }
  const copy = cell.cloneNode(true);
  copy.querySelectorAll('br').forEach((lineBreak) => {
    lineBreak.replaceWith(document.createTextNode('\n'));
  });
  Array.from(copy.querySelectorAll('table'))
    .reverse()
    .forEach((nestedTable) => {
      const text = Array.from(nestedTable.rows)
        .map((row) =>
          Array.from(row.cells)
            .map((nestedCell) => nestedCell.textContent.trim())
            .join(' | '),
        )
        .join('\n');
      nestedTable.replaceWith(document.createTextNode(text));
    });
  return copy.textContent
    .replace(/\u00a0/g, ' ')
    .replace(/[ \t]*\r?\n[ \t]*/g, '\n')
    .replace(/\n{2,}/g, '\n')
    .trim();
}

function escapeSpreadsheetXml(value) {
  return String(value ?? '')
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function getSpreadsheetColor(value) {
  const match = String(value || '').match(/rgba?\(([^)]+)\)/i);
  if (!match) {
    const hex = String(value || '').match(/^#([0-9a-f]{6})$/i);
    return hex ? `#${hex[1].toUpperCase()}` : '';
  }
  const channels = match[1].split(',').map((channel) => Number(channel.trim()));
  if (channels.length > 3 && channels[3] === 0) return '';
  if (channels.slice(0, 3).some((channel) => !Number.isFinite(channel))) {
    return '';
  }
  return `#${channels
    .slice(0, 3)
    .map((channel) =>
      Math.max(0, Math.min(255, Math.round(channel)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase()}`;
}

function getSpreadsheetBorder(computed, side) {
  const lineStyle = computed[`border${side}Style`];
  const width = Number.parseFloat(computed[`border${side}Width`]);
  const color = getSpreadsheetColor(computed[`border${side}Color`]);
  if (!color || !Number.isFinite(width) || width <= 0 || lineStyle === 'none') {
    return null;
  }
  const excelLineStyle =
    {
      dashed: 'Dash',
      dotted: 'Dot',
      double: 'Double',
    }[lineStyle] || 'Continuous';
  return {
    side,
    lineStyle: excelLineStyle,
    weight: Math.max(0.5, Math.min(3, Math.round(width * 2) / 2)),
    color,
  };
}

function registerSpreadsheetCellStyle(
  cell,
  styleRegistry,
  additionalBorders = [],
  containerCell = cell,
  removedBorders = [],
  alignmentOverride = {},
) {
  const computed = window.getComputedStyle(cell);
  const containerComputed =
    containerCell === cell ? computed : window.getComputedStyle(containerCell);
  const fontWeight = Number.parseInt(computed.fontWeight, 10);
  const fontSize = Number.parseFloat(computed.fontSize);
  const fontFamily = computed.fontFamily
    .split(',')[0]
    .trim()
    .replace(/^['"]|['"]$/g, '');
  const horizontal =
    {
      center: 'Center',
      right: 'Right',
      end: 'Right',
      justify: 'Justify',
    }[alignmentOverride.horizontal || containerComputed.textAlign] || 'Left';
  const vertical = {
    middle: 'Center',
    center: 'Center',
    top: 'Top',
    bottom: 'Bottom',
  }[alignmentOverride.vertical || containerComputed.verticalAlign];
  const bordersBySide = new Map(
    ['Top', 'Right', 'Bottom', 'Left']
      .map((side) => getSpreadsheetBorder(containerComputed, side))
      .filter(Boolean)
      .map((border) => [border.side, border]),
  );
  removedBorders.forEach((side) => bordersBySide.delete(side));
  additionalBorders.forEach((border) => {
    if (border) bordersBySide.set(border.side, border);
  });
  const style = {
    alignment: {
      horizontal,
      vertical,
      wrap: !['nowrap', 'pre'].includes(containerComputed.whiteSpace),
    },
    font: {
      family: fontFamily,
      size: Number.isFinite(fontSize)
        ? Math.max(1, Math.round(fontSize * 0.75 * 100) / 100)
        : null,
      bold: Number.isFinite(fontWeight)
        ? fontWeight >= 600
        : computed.fontWeight === 'bold',
      italic: computed.fontStyle === 'italic',
      underline: String(
        computed.textDecorationLine || computed.textDecoration || '',
      ).includes('underline'),
      color: getSpreadsheetColor(computed.color),
    },
    fill:
      getSpreadsheetColor(computed.backgroundColor) ||
      getSpreadsheetColor(containerComputed.backgroundColor),
    borders: Array.from(bordersBySide.values()),
  };
  const key = JSON.stringify(style);
  if (!styleRegistry.byKey.has(key)) {
    const id = `s${styleRegistry.styles.length + 1}`;
    styleRegistry.byKey.set(key, id);
    styleRegistry.styles.push({id, style});
  }
  return styleRegistry.byKey.get(key);
}

function createSpreadsheetStyleXml({id, style}) {
  const alignmentAttributes = [
    `ss:Horizontal="${style.alignment.horizontal}"`,
    ...(style.alignment.vertical
      ? [`ss:Vertical="${style.alignment.vertical}"`]
      : []),
    ...(style.alignment.wrap ? ['ss:WrapText="1"'] : []),
  ].join(' ');
  const fontAttributes = [
    ...(style.font.family
      ? [`ss:FontName="${escapeSpreadsheetXml(style.font.family)}"`]
      : []),
    ...(style.font.size ? [`ss:Size="${style.font.size}"`] : []),
    ...(style.font.bold ? ['ss:Bold="1"'] : []),
    ...(style.font.italic ? ['ss:Italic="1"'] : []),
    ...(style.font.underline ? ['ss:Underline="Single"'] : []),
    ...(style.font.color ? [`ss:Color="${style.font.color}"`] : []),
  ].join(' ');
  const interiorXml = style.fill
    ? `<Interior ss:Color="${style.fill}" ss:Pattern="Solid"/>`
    : '';
  const bordersXml = style.borders.length
    ? `<Borders>${style.borders
        .map(
          (border) =>
            `<Border ss:Position="${border.side}" ss:LineStyle="${border.lineStyle}" ss:Weight="${border.weight}" ss:Color="${border.color}"/>`,
        )
        .join('')}</Borders>`
    : '';
  return `<Style ss:ID="${id}"><Alignment ${alignmentAttributes}/><Font ${fontAttributes}/>${interiorXml}${bordersXml}</Style>`;
}

function createSpreadsheetWorksheetXml(
  sourceTable,
  exportedTable,
  sheetName,
  styleRegistry,
) {
  const rows = [];
  const expandRows = (source, exported) => {
    const expandedRows = [];
    const sourceRows = Array.from(source.rows);
    const exportedRows = Array.from(exported.rows);
    if (sourceRows.length !== exportedRows.length) {
      throw new Error(`Không đồng nhất số dòng tại sheet "${sheetName}".`);
    }

    sourceRows.forEach((sourceRow, rowIndex) => {
      const sourceCells = Array.from(sourceRow.cells);
      const exportedCells = Array.from(exportedRows[rowIndex].cells);
      if (sourceCells.length !== exportedCells.length) {
        throw new Error(`Không đồng nhất số ô tại sheet "${sheetName}".`);
      }

      const titleIndex = sourceCells.findIndex((cell) =>
        cell.classList.contains('dn-header-title'),
      );
      if (titleIndex >= 0 && sourceCells.length === 2) {
        const gateIndex = titleIndex === 0 ? 1 : 0;
        const titleParts = ['.dn-fwd-name', '.dn-doc-name', '.dn-doc-sub']
          .map((selector) => ({
            source: sourceCells[titleIndex].querySelector(selector),
            exported: exportedCells[titleIndex].querySelector(selector),
          }))
          .filter(({source, exported}) => source && exported);
        const gateLines = getExportCellText(exportedCells[gateIndex])
          .split('\n')
          .map((line) => line.trim())
          .filter(Boolean);
        const lineCount = Math.max(titleParts.length, gateLines.length);
        const sourceRowHeight = Number.parseFloat(
          window.getComputedStyle(sourceRow).height,
        );
        const titleContentHeight = titleParts.reduce(
          (total, part) => total + part.source.getBoundingClientRect().height,
          0,
        );
        const extraHeight =
          Number.isFinite(sourceRowHeight) &&
          sourceRowHeight > titleContentHeight
            ? (sourceRowHeight - titleContentHeight) / lineCount
            : 0;

        for (let lineIndex = 0; lineIndex < lineCount; lineIndex += 1) {
          const styleCells = sourceCells.slice();
          const textOverrides = sourceCells.map(() => undefined);
          const titlePart = titleParts[lineIndex];
          if (titlePart) {
            styleCells[titleIndex] = titlePart.source;
            textOverrides[titleIndex] = getExportCellText(titlePart.exported);
          }
          if (lineIndex === 0) {
            styleCells[gateIndex] =
              sourceCells[gateIndex].querySelector('strong') ||
              sourceCells[gateIndex];
          }
          textOverrides[gateIndex] = gateLines[lineIndex] || '';
          expandedRows.push({
            sourceRow,
            sourceCells,
            exportedCells,
            styleCells,
            textOverrides,
            rowHeightPx: titlePart
              ? titlePart.source.getBoundingClientRect().height + extraHeight
              : sourceRowHeight / lineCount,
            removedBorders: [
              ...(lineIndex > 0 ? ['Top'] : []),
              ...(lineIndex < lineCount - 1 ? ['Bottom'] : []),
            ],
            alignmentOverrides: {
              [gateIndex]: {horizontal: 'Left', vertical: 'Top'},
            },
            wrappers: [],
          });
        }
        return;
      }

      if (sourceCells.length === 1) {
        const sourceNestedTable = sourceCells[0].querySelector('table');
        const exportedNestedTable = exportedCells[0].querySelector('table');
        if (sourceNestedTable && exportedNestedTable) {
          const nestedRows = expandRows(sourceNestedTable, exportedNestedTable);
          nestedRows.forEach((row, nestedIndex) => {
            row.wrappers.push({
              cell: sourceCells[0],
              nestedTable: sourceNestedTable,
              first: nestedIndex === 0,
              last: nestedIndex === nestedRows.length - 1,
            });
          });
          expandedRows.push(...nestedRows);
          return;
        }
      }

      expandedRows.push({sourceRow, sourceCells, exportedCells, wrappers: []});
    });
    return expandedRows;
  };
  rows.push(...expandRows(sourceTable, exportedTable));

  const boundaries = [];
  const addBoundary = (position) => {
    if (Number.isFinite(position)) boundaries.push(position);
  };
  const gridHeader = sourceTable.querySelector('tr.dn-grid-header');
  const rootGridCells = gridHeader ? Array.from(gridHeader.cells) : [];
  const boundaryCells =
    rootGridCells.length > 0
      ? rootGridCells
      : Array.from(sourceTable.querySelectorAll('td, th'));
  boundaryCells.forEach((element) => {
    const rect = element.getBoundingClientRect();
    addBoundary(rect.left);
    addBoundary(rect.right);
  });
  const sortedBoundaries = boundaries.sort((left, right) => left - right);
  const columnBoundaries = sortedBoundaries.reduce((unique, boundary) => {
    if (
      unique.length === 0 ||
      Math.abs(boundary - unique[unique.length - 1]) > 0.75
    ) {
      unique.push(boundary);
    }
    return unique;
  }, []);
  if (columnBoundaries.length < 2) {
    throw new Error(
      `Không xác định được độ rộng cột tại sheet "${sheetName}".`,
    );
  }
  const getBoundaryIndex = (position) => {
    let closestIndex = 0;
    let closestDistance = Infinity;
    columnBoundaries.forEach((boundary, index) => {
      const distance = Math.abs(boundary - position);
      if (distance < closestDistance) {
        closestIndex = index;
        closestDistance = distance;
      }
    });
    return closestIndex;
  };
  const mapCellRectToRootGrid = (rect, wrappers) => {
    let left = rect.left;
    let right = rect.right;
    wrappers.forEach(({cell, nestedTable}) => {
      const wrapperRect = cell.getBoundingClientRect();
      const tableRect = nestedTable.getBoundingClientRect();
      const tableWidth = tableRect.width || tableRect.right - tableRect.left;
      if (tableWidth > 0) {
        left =
          wrapperRect.left +
          ((left - tableRect.left) / tableWidth) * wrapperRect.width;
        right =
          wrapperRect.left +
          ((right - tableRect.left) / tableWidth) * wrapperRect.width;
      }
    });
    return {left, right};
  };

  const occupiedCells = [];
  const rowsXml = rows.map(
    (
      {
        sourceRow,
        sourceCells,
        exportedCells,
        styleCells,
        textOverrides,
        rowHeightPx,
        removedBorders,
        alignmentOverrides,
        wrappers,
      },
      rowIndex,
    ) => {
      occupiedCells[rowIndex] = occupiedCells[rowIndex] || [];
      let nextColumnIndex = 0;
      const orderedSourceCells = sourceCells.slice().sort((left, right) => {
        const leftRect = mapCellRectToRootGrid(
          left.getBoundingClientRect(),
          wrappers,
        );
        const rightRect = mapCellRectToRootGrid(
          right.getBoundingClientRect(),
          wrappers,
        );
        return leftRect.left - rightRect.left;
      });
      const cellsXml = sourceCells
        .map((sourceCell, cellIndex) => ({
          sourceCell,
          exportedCell: exportedCells[cellIndex],
          styleCell: styleCells ? styleCells[cellIndex] : sourceCell,
          textOverride: textOverrides ? textOverrides[cellIndex] : undefined,
          alignmentOverride: alignmentOverrides
            ? alignmentOverrides[cellIndex]
            : undefined,
          rect: mapCellRectToRootGrid(
            sourceCell.getBoundingClientRect(),
            wrappers,
          ),
        }))
        .sort((left, right) => left.rect.left - right.rect.left)
        .map(
          ({
            sourceCell,
            exportedCell,
            styleCell,
            textOverride,
            alignmentOverride,
            rect,
          }) => {
            let columnIndex = getBoundaryIndex(rect.left);
            while (occupiedCells[rowIndex][columnIndex]) columnIndex += 1;
            const rowSpan = Math.max(1, sourceCell.rowSpan || 1);
            const columnSpan = Math.max(
              1,
              getBoundaryIndex(rect.right) - columnIndex,
            );
            const additionalBorders = [];
            wrappers.forEach(({cell: wrapperCell, first, last}) => {
              const wrapperStyle = window.getComputedStyle(wrapperCell);
              const isFirstCell = sourceCell === orderedSourceCells[0];
              const isLastCell =
                sourceCell ===
                orderedSourceCells[orderedSourceCells.length - 1];
              if (first) {
                additionalBorders.push(
                  getSpreadsheetBorder(wrapperStyle, 'Top'),
                );
              }
              if (last) {
                additionalBorders.push(
                  getSpreadsheetBorder(wrapperStyle, 'Bottom'),
                );
              }
              if (isFirstCell) {
                additionalBorders.push(
                  getSpreadsheetBorder(wrapperStyle, 'Left'),
                );
              }
              if (isLastCell) {
                additionalBorders.push(
                  getSpreadsheetBorder(wrapperStyle, 'Right'),
                );
              }
            });
            const styleId = registerSpreadsheetCellStyle(
              styleCell,
              styleRegistry,
              additionalBorders,
              sourceCell,
              removedBorders,
              alignmentOverride,
            );
            const indexAttribute =
              columnIndex === nextColumnIndex
                ? ''
                : ` ss:Index="${columnIndex + 1}"`;
            const mergeAcross =
              columnSpan > 1 ? ` ss:MergeAcross="${columnSpan - 1}"` : '';
            const mergeDown =
              rowSpan > 1 ? ` ss:MergeDown="${rowSpan - 1}"` : '';
            const cellText =
              textOverride === undefined
                ? getExportCellText(exportedCell)
                : textOverride;
            const cellXml = `<Cell${indexAttribute} ss:StyleID="${styleId}"${mergeAcross}${mergeDown}><Data ss:Type="String" xml:space="preserve">${escapeSpreadsheetXml(cellText)}</Data></Cell>`;

            for (
              let mergedRow = rowIndex;
              mergedRow < rowIndex + rowSpan;
              mergedRow += 1
            ) {
              occupiedCells[mergedRow] = occupiedCells[mergedRow] || [];
              for (
                let mergedColumn = columnIndex;
                mergedColumn < columnIndex + columnSpan;
                mergedColumn += 1
              ) {
                occupiedCells[mergedRow][mergedColumn] = true;
              }
            }
            nextColumnIndex = columnIndex + columnSpan;
            return cellXml;
          },
        );

      const rowHeight =
        rowHeightPx ??
        Number.parseFloat(window.getComputedStyle(sourceRow).height);
      const heightAttribute =
        Number.isFinite(rowHeight) && rowHeight > 0
          ? ` ss:Height="${Math.round(rowHeight * 0.75 * 100) / 100}"`
          : '';
      return `<Row${heightAttribute}>${cellsXml.join('')}</Row>`;
    },
  );

  const columnsXml = columnBoundaries
    .slice(1)
    .map((boundary, index) => {
      const width = boundary - columnBoundaries[index];
      return `<Column ss:Width="${Math.round(width * 0.75 * 100) / 100}"/>`;
    })
    .join('');

  return `<Worksheet ss:Name="${escapeSpreadsheetXml(sheetName)}"><Table ss:ExpandedColumnCount="${columnBoundaries.length - 1}" ss:ExpandedRowCount="${rowsXml.length}">${columnsXml}${rowsXml.join('')}</Table></Worksheet>`;
}

function getSpreadsheetColumnName(columnIndex) {
  let name = '';
  let index = columnIndex + 1;
  while (index > 0) {
    const remainder = (index - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    index = Math.floor((index - 1) / 26);
  }
  return name;
}

function getSpreadsheetXmlAttribute(attributes, name) {
  const match = attributes.match(new RegExp(`(?:^|\\s)ss:${name}="([^"]*)"`));
  return match ? match[1] : '';
}

function decodeSpreadsheetXml(value) {
  const entities = {
    '&lt;': '<',
    '&gt;': '>',
    '&quot;': '"',
    '&apos;': "'",
    '&amp;': '&',
  };
  return value.replace(
    /&(?:lt|gt|quot|apos|amp);/g,
    (entity) => entities[entity],
  );
}

function registerXlsxBorderStyle(styleRegistry, styleIndex, visibleSides) {
  const original = styleRegistry.styles[styleIndex - 1];
  if (!original) return styleIndex;
  const sides = new Set(visibleSides);
  const style = {
    ...original.style,
    borders: original.style.borders.filter((border) =>
      sides.has(border.side.toLowerCase()),
    ),
  };
  const key = JSON.stringify(style);
  let styleId = styleRegistry.byKey.get(key);
  if (!styleId) {
    styleId = `s${styleRegistry.styles.length + 1}`;
    styleRegistry.byKey.set(key, styleId);
    styleRegistry.styles.push({id: styleId, style});
  }
  return Number(styleId.slice(1));
}

function createXlsxWorksheetXml(spreadsheetXml, styleRegistry) {
  const worksheetMatch = spreadsheetXml.match(
    /<Worksheet\b([^>]*)><Table\b([^>]*)>([\s\S]*?)<\/Table><\/Worksheet>/,
  );
  if (!worksheetMatch) {
    throw new Error('Không thể đọc cấu trúc sheet để tạo file XLSX.');
  }

  const worksheetName = decodeSpreadsheetXml(
    getSpreadsheetXmlAttribute(worksheetMatch[1], 'Name'),
  );
  const tableContent = worksheetMatch[3];
  const columns = [];
  const columnPattern = /<Column\b([^>]*)\/>/g;
  let columnMatch;
  while ((columnMatch = columnPattern.exec(tableContent))) {
    const widthPoints = Number(
      getSpreadsheetXmlAttribute(columnMatch[1], 'Width'),
    );
    if (Number.isFinite(widthPoints) && widthPoints > 0) {
      const widthPixels = widthPoints / 0.75;
      columns.push(
        `<col min="${columns.length + 1}" max="${columns.length + 1}" width="${Math.max(0.1, (widthPixels - 5) / 7).toFixed(2)}" customWidth="1"/>`,
      );
    } else {
      columns.push(
        `<col min="${columns.length + 1}" max="${columns.length + 1}" width="8.43"/>`,
      );
    }
  }

  const merges = [];
  const rows = [];
  const images = [];
  const scheduledCells = new Map();
  let maxColumn = columns.length;
  let rowIndex = 0;
  const rowPattern = /<Row\b([^>]*)>([\s\S]*?)<\/Row>/g;
  let rowMatch;
  while ((rowMatch = rowPattern.exec(tableContent))) {
    rowIndex += 1;
    let columnIndex = 0;
    const cells = scheduledCells.get(rowIndex) || [];
    const cellPattern =
      /<Cell\b([^>]*)><Data\b[^>]*>([\s\S]*?)<\/Data><\/Cell>/g;
    let cellMatch;
    while ((cellMatch = cellPattern.exec(rowMatch[2]))) {
      const attributes = cellMatch[1];
      const explicitIndex = Number(
        getSpreadsheetXmlAttribute(attributes, 'Index'),
      );
      if (explicitIndex > 0) columnIndex = explicitIndex - 1;

      const mergeAcross =
        Number(getSpreadsheetXmlAttribute(attributes, 'MergeAcross')) || 0;
      const mergeDown =
        Number(getSpreadsheetXmlAttribute(attributes, 'MergeDown')) || 0;
      const styleId = getSpreadsheetXmlAttribute(attributes, 'StyleID');
      const styleIndex = Number(styleId.replace(/^s/, '')) || 0;
      const cellReference = `${getSpreadsheetColumnName(columnIndex)}${rowIndex}`;
      let cellText = decodeSpreadsheetXml(cellMatch[2]);
      const signaturePrefix = '__DELIVERY_SIGNATURE__data:image/png;base64,';
      if (cellText.startsWith(signaturePrefix)) {
        const base64 = cellText.slice(signaturePrefix.length);
        const binary = window.atob(base64);
        const bytes = new Uint8Array(binary.length);
        for (let byteIndex = 0; byteIndex < binary.length; byteIndex += 1) {
          bytes[byteIndex] = binary.charCodeAt(byteIndex);
        }
        images.push({
          row: rowIndex - 1,
          column: columnIndex,
          rowSpan: mergeDown + 1,
          columnSpan: mergeAcross + 1,
          bytes,
        });
        cellText = '';
      }
      if (mergeAcross > 0 || mergeDown > 0) {
        const endReference = `${getSpreadsheetColumnName(columnIndex + mergeAcross)}${rowIndex + mergeDown}`;
        merges.push(`<mergeCell ref="${cellReference}:${endReference}"/>`);
        for (let mergedRow = 0; mergedRow <= mergeDown; mergedRow += 1) {
          for (
            let mergedColumn = 0;
            mergedColumn <= mergeAcross;
            mergedColumn += 1
          ) {
            const visibleSides = [
              ...(mergedRow === 0 ? ['top'] : []),
              ...(mergedRow === mergeDown ? ['bottom'] : []),
              ...(mergedColumn === 0 ? ['left'] : []),
              ...(mergedColumn === mergeAcross ? ['right'] : []),
            ];
            const cellStyleIndex = registerXlsxBorderStyle(
              styleRegistry,
              styleIndex,
              visibleSides,
            );
            const mergedCellReference = `${getSpreadsheetColumnName(columnIndex + mergedColumn)}${rowIndex + mergedRow}`;
            const cellXml =
              mergedRow === 0 && mergedColumn === 0
                ? `<c r="${mergedCellReference}" s="${cellStyleIndex}" t="inlineStr"><is><t xml:space="preserve">${escapeSpreadsheetXml(cellText)}</t></is></c>`
                : `<c r="${mergedCellReference}" s="${cellStyleIndex}"/>`;
            const targetRow = rowIndex + mergedRow;
            if (targetRow === rowIndex) {
              cells.push({
                columnIndex: columnIndex + mergedColumn,
                xml: cellXml,
              });
            } else {
              const targetCells = scheduledCells.get(targetRow) || [];
              targetCells.push({
                columnIndex: columnIndex + mergedColumn,
                xml: cellXml,
              });
              scheduledCells.set(targetRow, targetCells);
            }
          }
        }
      } else {
        cells.push({
          columnIndex,
          xml: `<c r="${cellReference}" s="${styleIndex}" t="inlineStr"><is><t xml:space="preserve">${escapeSpreadsheetXml(cellText)}</t></is></c>`,
        });
      }

      columnIndex += mergeAcross + 1;
      maxColumn = Math.max(maxColumn, columnIndex);
    }

    const rowHeight = Number(getSpreadsheetXmlAttribute(rowMatch[1], 'Height'));
    const heightAttribute =
      Number.isFinite(rowHeight) && rowHeight > 0
        ? ` ht="${rowHeight}" customHeight="1"`
        : '';
    rows.push(
      `<row r="${rowIndex}"${heightAttribute}>${cells
        .sort((left, right) => left.columnIndex - right.columnIndex)
        .map((cell) => cell.xml)
        .join('')}</row>`,
    );
  }

  const maxRow = Math.max(rowIndex, 1);
  const dimension = `A1:${getSpreadsheetColumnName(Math.max(maxColumn - 1, 0))}${maxRow}`;
  const columnsXml = columns.length ? `<cols>${columns.join('')}</cols>` : '';
  const mergesXml = merges.length
    ? `<mergeCells count="${merges.length}">${merges.join('')}</mergeCells>`
    : '';
  const drawingXml = images.length ? '<drawing r:id="rId1"/>' : '';
  const relationshipNamespace = images.length
    ? ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    : '';
  const worksheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"${relationshipNamespace}><dimension ref="${dimension}"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>${columnsXml}<sheetData>${rows.join('')}</sheetData>${mergesXml}<pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>${drawingXml}</worksheet>`;
  return {name: worksheetName, xml: worksheet, images};
}

function createXlsxStylesXml(styleRegistry) {
  const defaultFont =
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>';
  const fonts = [defaultFont];
  const fills = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ];
  const borders = [
    '<border><left/><right/><top/><bottom/><diagonal/></border>',
  ];
  const cellFormats = [
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
  ];

  styleRegistry.styles.forEach(({style}, index) => {
    const fontColor = style.font.color
      ? `<color rgb="FF${style.font.color.slice(1)}"/>`
      : '';
    fonts.push(
      `<font>${style.font.bold ? '<b/>' : ''}${style.font.italic ? '<i/>' : ''}${style.font.underline ? '<u/>' : ''}${style.font.size ? `<sz val="${style.font.size}"/>` : ''}${fontColor}<name val="${escapeSpreadsheetXml(style.font.family || 'Arial')}"/></font>`,
    );

    let fillId = 0;
    if (style.fill) {
      fillId = fills.length;
      fills.push(
        `<fill><patternFill patternType="solid"><fgColor rgb="FF${style.fill.slice(1)}"/><bgColor indexed="64"/></patternFill></fill>`,
      );
    }

    const bordersBySide = new Map(
      style.borders.map((border) => [border.side.toLowerCase(), border]),
    );
    const borderXml = ['left', 'right', 'top', 'bottom']
      .map((side) => {
        const border = bordersBySide.get(side);
        if (!border) return `<${side}/>`;
        const lineStyle =
          border.lineStyle === 'Double'
            ? 'double'
            : border.lineStyle === 'Dash'
              ? 'dashed'
              : border.lineStyle === 'Dot'
                ? 'dotted'
                : border.weight >= 2.5
                  ? 'thick'
                  : border.weight >= 1.5
                    ? 'medium'
                    : 'thin';
        return `<${side} style="${lineStyle}"><color rgb="FF${border.color.slice(1)}"/></${side}>`;
      })
      .join('');
    const borderId = borders.length;
    borders.push(`<border>${borderXml}<diagonal/></border>`);

    const horizontal = style.alignment.horizontal.toLowerCase();
    const vertical =
      style.alignment.vertical === 'Center'
        ? 'center'
        : style.alignment.vertical
          ? style.alignment.vertical.toLowerCase()
          : '';
    const alignment = [
      `horizontal="${horizontal}"`,
      ...(vertical ? [`vertical="${vertical}"`] : []),
      ...(style.alignment.wrap ? ['wrapText="1"'] : []),
    ].join(' ');
    cellFormats.push(
      `<xf numFmtId="0" fontId="${index + 1}" fillId="${fillId}" borderId="${borderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ${alignment}/></xf>`,
    );
  });

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${cellFormats.length}">${cellFormats.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
}

function createStoredZip(files) {
  const encoder = new TextEncoder();
  const crc32 = (bytes) => {
    let crc = 0xffffffff;
    bytes.forEach((byte) => {
      crc ^= byte;
      for (let bit = 0; bit < 8; bit += 1) {
        crc = crc & 1 ? (crc >>> 1) ^ 0xedb88320 : crc >>> 1;
      }
    });
    return (crc ^ 0xffffffff) >>> 0;
  };
  const write16 = (view, offset, value) => view.setUint16(offset, value, true);
  const write32 = (view, offset, value) => view.setUint32(offset, value, true);
  const localParts = [];
  const centralParts = [];
  let localOffset = 0;

  files.forEach(({name, content}) => {
    const nameBytes = encoder.encode(name);
    const dataBytes =
      content instanceof Uint8Array ? content : encoder.encode(content);
    const checksum = crc32(dataBytes);
    const localHeader = new Uint8Array(30 + nameBytes.length);
    const localView = new DataView(localHeader.buffer);
    write32(localView, 0, 0x04034b50);
    write16(localView, 4, 20);
    write16(localView, 6, 0x0800);
    write16(localView, 8, 0);
    write32(localView, 14, checksum);
    write32(localView, 18, dataBytes.length);
    write32(localView, 22, dataBytes.length);
    write16(localView, 26, nameBytes.length);
    localHeader.set(nameBytes, 30);
    localParts.push(localHeader, dataBytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const centralView = new DataView(centralHeader.buffer);
    write32(centralView, 0, 0x02014b50);
    write16(centralView, 4, 20);
    write16(centralView, 6, 20);
    write16(centralView, 8, 0x0800);
    write16(centralView, 10, 0);
    write32(centralView, 16, checksum);
    write32(centralView, 20, dataBytes.length);
    write32(centralView, 24, dataBytes.length);
    write16(centralView, 28, nameBytes.length);
    write32(centralView, 42, localOffset);
    centralHeader.set(nameBytes, 46);
    centralParts.push(centralHeader);
    localOffset += localHeader.length + dataBytes.length;
  });

  const centralSize = centralParts.reduce(
    (total, part) => total + part.length,
    0,
  );
  const endRecord = new Uint8Array(22);
  const endView = new DataView(endRecord.buffer);
  write32(endView, 0, 0x06054b50);
  write16(endView, 8, files.length);
  write16(endView, 10, files.length);
  write32(endView, 12, centralSize);
  write32(endView, 16, localOffset);
  const parts = [...localParts, ...centralParts, endRecord];
  const zipData = new Uint8Array(
    parts.reduce((total, part) => total + part.length, 0),
  );
  let zipOffset = 0;
  parts.forEach((part) => {
    zipData.set(part, zipOffset);
    zipOffset += part.length;
  });
  return zipData;
}

function createXlsxWorkbookData(worksheetsXml, styleRegistry) {
  const worksheets = worksheetsXml.map((worksheetXml) =>
    createXlsxWorksheetXml(worksheetXml, styleRegistry),
  );
  let nextImageId = 1;
  worksheets.forEach((worksheet, sheetIndex) => {
    worksheet.images.forEach((image, imageIndex) => {
      image.relationshipId = `rId${imageIndex + 1}`;
      image.mediaName = `image${nextImageId}.png`;
      nextImageId += 1;
    });
  });
  const workbookRelationships = worksheets
    .map(
      (_, index) =>
        `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`,
    )
    .join('');
  const workbookSheets = worksheets
    .map(
      (worksheet, index) =>
        `<sheet name="${escapeSpreadsheetXml(worksheet.name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`,
    )
    .join('');
  const contentTypes = [
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    ...(nextImageId > 1
      ? ['<Default Extension="png" ContentType="image/png"/>']
      : []),
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ...worksheets.map(
      (_, index) =>
        `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    ),
    ...worksheets
      .map((worksheet, index) =>
        worksheet.images.length
          ? `<Override PartName="/xl/drawings/drawing${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
          : '',
      )
      .filter(Boolean),
  ].join('');
  const files = [
    {
      name: '[Content_Types].xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${contentTypes}</Types>`,
    },
    {
      name: '_rels/.rels',
      content:
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    },
    {
      name: 'xl/workbook.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${workbookSheets}</sheets></workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${workbookRelationships}<Relationship Id="rId${worksheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    },
    {
      name: 'xl/styles.xml',
      content: createXlsxStylesXml(styleRegistry),
    },
    ...worksheets.map((worksheet, index) => ({
      name: `xl/worksheets/sheet${index + 1}.xml`,
      content: worksheet.xml,
    })),
    ...worksheets.flatMap((worksheet, index) => {
      if (worksheet.images.length === 0) return [];
      const drawingRelationships = worksheet.images
        .map(
          (image) =>
            `<Relationship Id="${image.relationshipId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${image.mediaName}"/>`,
        )
        .join('');
      const worksheetRelationship = {
        name: `xl/worksheets/_rels/sheet${index + 1}.xml.rels`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${index + 1}.xml"/></Relationships>`,
      };
      const drawing = {
        name: `xl/drawings/drawing${index + 1}.xml`,
        content: createXlsxDrawingXml(worksheet.images),
      };
      const drawingRelationship = {
        name: `xl/drawings/_rels/drawing${index + 1}.xml.rels`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawingRelationships}</Relationships>`,
      };
      const media = worksheet.images.map((image) => ({
        name: `xl/media/${image.mediaName}`,
        content: image.bytes,
      }));
      return [worksheetRelationship, drawing, drawingRelationship, ...media];
    }),
  ];
  return createStoredZip(files);
}

function createXlsxDrawingXml(images) {
  const anchors = images
    .map(
      (image, index) =>
        `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${image.column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${image.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${image.column + image.columnSpan}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${image.row + image.rowSpan}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="Warehouse Signature ${index + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${image.relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`,
    )
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`;
}

function getUniqueWorksheetName(name, usedNames) {
  const invalidCharacters = ['\\', '/', '?', '*', '[', ']', ':'];
  let baseName = Array.from(String(name || 'Sheet'))
    .map((character) =>
      invalidCharacters.includes(character) ? ' ' : character,
    )
    .join('')
    .replace(/^'+|'+$/g, '')
    .trim()
    .slice(0, 31);
  if (!baseName) baseName = 'Sheet';

  let worksheetName = baseName;
  let suffixNumber = 2;
  while (usedNames.has(worksheetName.toLowerCase())) {
    const suffix = ` (${suffixNumber})`;
    worksheetName = `${baseName.slice(0, 31 - suffix.length)}${suffix}`;
    suffixNumber += 1;
  }
  usedNames.add(worksheetName.toLowerCase());
  return worksheetName;
}


function collectExportedStyles() {
  return Array.from(document.styleSheets)
    .map((sheet) => {
      try {
        return Array.from(sheet.cssRules)
          .map((rule) => rule.cssText)
          .join('\n');
      } catch {
        return '';
      }
    })
    .filter(Boolean)
    .join('\n');
}

export function exportTripPaperToXls(trip, paperElement) {
  if (!trip || !paperElement) {
    throw new Error('Không tìm thấy biên bản để xuất.');
  }
  const fileName = `{trip.forwarder.replace(/\s+/g, '_')}_BBGH_{trip.sheetTab.replace(/\s+/g, '_')}.xls`;
  const exportedPaper = cloneTripPaperForExport(trip, paperElement);
  const exportedStyles = collectExportedStyles();
  const htmlDoc = `
    <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
      <head>
        <meta charset="UTF-8" />
        <style>{exportedStyles}</style>
      </head>
      <body>
        <div class="delivery-note-paper">{exportedPaper.innerHTML}</div>
      </body>
    </html>
  `;
  const blob = new Blob([htmlDoc], {
    type: 'application/vnd.ms-excel;charset=utf-8',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return fileName;
}

export {
  cloneTripPaperForExport,
  createSpreadsheetWorksheetXml,
  createXlsxWorkbookData,
  getUniqueWorksheetName,
};
