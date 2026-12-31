import {
  buildMultiPalletGroupKey,
  formatDisplayDate,
} from '../services/orderPacking.js';

export const PK_COPY_COLUMNS = [
  'Ngày',
  'Model',
  'Mã hàng',
  'DN',
  'Thị trường',
  'NCU/CU',
  'Remark',
  'LAYER',
  'Type (CT)',
  'Forwarder',
  'SL Pallet (O)',
  'Hộp trống (P)',
  'Hộp có hàng (Q)',
  'Tổng hộp (R)',
];

const MISSING_MASTER_BG = '#FEE2E2';

export function escapeHtmlCell(val) {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function sanitizeTsvCell(val) {
  return String(val ?? '')
    .replace(/[\t\r\n]+/g, ' ')
    .trim();
}

export function resolvePkRowBgColor(row, colorMap) {
  if (!row) return '';
  if (row.missingMaster) return MISSING_MASTER_BG;
  if (!colorMap || typeof colorMap.get !== 'function') return '';
  const groupKey = buildMultiPalletGroupKey(row);
  return groupKey ? colorMap.get(groupKey) || '' : '';
}

/**
 * Chuyển 1 dòng Check sheet PK thành đúng 14 cột tính từ "Ngày" hất sang phải
 * (bỏ NO, Người kiểm tra, Phân loại JP để dán thẳng vào file Order packing đóng gói cho OP).
 */
export function getPkCopyRowCells(row) {
  const numOrZero = (v) => {
    const n = Number(v);
    return Number.isFinite(n) ? n : 0;
  };
  return [
    { value: formatDisplayDate(row?.shipDate), align: 'center' },
    { value: row?.model || '-', align: 'center' },
    { value: row?.sku || '', align: 'left', isText: true },
    { value: row?.dn || '', align: 'center', isText: true },
    { value: row?.country || '', align: 'center' },
    { value: row?.ncuCu || '', align: 'center' },
    { value: row?.remark || '', align: 'left' },
    { value: row?.isFullPallet ? '-' : 'Non Full Pallet', align: 'center' },
    {
      value: row?.ct !== '' && row?.ct !== null && row?.ct !== undefined ? row.ct : '-',
      align: 'center',
    },
    { value: row?.forwarder || '', align: 'center' },
    { value: numOrZero(row?.palletQty), align: 'right', isNumber: true },
    { value: numOrZero(row?.emptyBoxes), align: 'right', isNumber: true },
    { value: numOrZero(row?.filledBoxes), align: 'right', isNumber: true },
    { value: numOrZero(row?.totalBoxes), align: 'right', isNumber: true },
  ];
}

/**
 * Tạo payload cả HTML (giữ nguyên màu nền chia pallet khi dán vào Google Sheets / Excel)
 * và TSV thuần (dự phòng khi dán vào trình soạn thảo text).
 */
export function buildPkCopyPayload(rows = [], colorMap = null) {
  const safeRows = Array.isArray(rows) ? rows : [];
  const htmlRows = [];
  const tsvRows = [];

  for (const row of safeRows) {
    const bg = resolvePkRowBgColor(row, colorMap);
    const cells = getPkCopyRowCells(row);
    const tdHtml = cells
      .map((cell) => {
        const styles = [
          'border:1px solid #d1d5db',
          'padding:4px 8px',
          `text-align:${cell.align}`,
          'font-family:Arial,sans-serif',
          'font-size:10pt',
          'color:#111827',
          'white-space:nowrap',
        ];
        if (bg) {
          styles.push(`background-color:${bg}`);
        }
        if (cell.isText) {
          styles.push("mso-number-format:'\\@'");
        }
        if (cell.value === 'Non Full Pallet') {
          styles.push('color:#b91c1c', 'font-weight:600');
        }
        const raw = escapeHtmlCell(String(cell.value ?? '').replace(/[\t\r\n]+/g, ' '));
        return `<td${bg ? ` bgcolor="${escapeHtmlCell(bg)}"` : ''} style="${styles.join(';')}">${raw}</td>`;
      })
      .join('');

    htmlRows.push(`<tr>${tdHtml}</tr>`);
    tsvRows.push(cells.map((c) => sanitizeTsvCell(c.value)).join('\t'));
  }

  const html =
    `<table border="1" cellspacing="0" cellpadding="0" style="border-collapse:collapse;">` +
    `<tbody>${htmlRows.join('')}</tbody></table>`;
  const tsv = tsvRows.join('\n');

  return {
    rowCount: safeRows.length,
    colCount: PK_COPY_COLUMNS.length,
    html,
    tsv,
  };
}

export function getPkSelectionState(selectedIds, filteredRows = []) {
  const set = selectedIds instanceof Set ? selectedIds : new Set();
  const safeRows = Array.isArray(filteredRows) ? filteredRows : [];
  const selectedRows = safeRows.filter((r) => set.has(r.id));
  const selectedCount = selectedRows.length;
  const totalCount = safeRows.length;
  return {
    selectedRows,
    selectedCount,
    totalCount,
    allSelected: totalCount > 0 && selectedCount === totalCount,
    someSelected: selectedCount > 0 && selectedCount < totalCount,
  };
}

/**
 * Click vào checkbox ở tiêu đề cột NO:
 * - Nếu chưa chọn hết các dòng đang lọc -> chọn HẾT các dòng đang lọc
 * - Nếu đã chọn hết -> bỏ chọn các dòng đang lọc
 */
export function toggleAllPkSelection(selectedIds, filteredRows = []) {
  const next = new Set(selectedIds instanceof Set ? selectedIds : []);
  const safeRows = Array.isArray(filteredRows) ? filteredRows : [];
  const { allSelected } = getPkSelectionState(next, safeRows);
  if (allSelected) {
    for (const r of safeRows) next.delete(r.id);
  } else {
    for (const r of safeRows) next.add(r.id);
  }
  return next;
}

/**
 * Ghi HTML (giữ màu nền pallet) + TSV vào Clipboard.
 * Có 3 tầng: ClipboardItem (hiện đại) -> contenteditable execCommand (dự phòng giữ màu) -> writeText TSV.
 */
export async function writeRichTableToClipboard({ html, tsv }) {
  if (
    typeof navigator !== 'undefined' &&
    navigator.clipboard &&
    typeof navigator.clipboard.write === 'function' &&
    typeof ClipboardItem !== 'undefined'
  ) {
    try {
      const item = new ClipboardItem({
        'text/html': new Blob([html], { type: 'text/html' }),
        'text/plain': new Blob([tsv], { type: 'text/plain' }),
      });
      await navigator.clipboard.write([item]);
      return { ok: true, method: 'clipboard-item' };
    } catch {
      // Fallback sang execCommand bên dưới nếu trình duyệt chặn ClipboardItem
    }
  }

  if (typeof document !== 'undefined' && typeof window !== 'undefined') {
    const host = document.createElement('div');
    host.contentEditable = 'true';
    host.style.position = 'fixed';
    host.style.left = '-99999px';
    host.style.top = '0';
    host.style.opacity = '0';
    host.style.pointerEvents = 'none';
    host.innerHTML = html;
    document.body.appendChild(host);

    const selection = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(host);
    selection?.removeAllRanges();
    selection?.addRange(range);

    let copied = false;
    try {
      copied = document.execCommand('copy');
    } catch {
      copied = false;
    } finally {
      selection?.removeAllRanges();
      document.body.removeChild(host);
    }
    if (copied) {
      return { ok: true, method: 'exec-command' };
    }
  }

  if (
    typeof navigator !== 'undefined' &&
    navigator.clipboard &&
    typeof navigator.clipboard.writeText === 'function'
  ) {
    await navigator.clipboard.writeText(tsv);
    return { ok: true, method: 'plain-text' };
  }

  throw new Error('Trình duyệt không hỗ trợ copy tự động vào Clipboard.');
}
