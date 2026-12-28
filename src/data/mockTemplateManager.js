import {DELIVERY_NOTE_LAYOUTS, FORM_METADATA} from '../constants/carriers';

export const DATA_FIELD_OPTIONS = [
  {value: 'no', label: 'no — Số thứ tự (No.)'},
  {value: 'dnn', label: 'dnn — Số DNN'},
  {value: 'plts', label: 'plts — Số Pallet (PLTS)'},
  {value: 'box', label: 'box — Số BOX'},
  {value: 'loose', label: 'loose — Loose CTNs / Project'},
  {value: 'gps', label: 'gps — GPS Qty'},
  {value: 'inv', label: 'inv — Invoice'},
  {value: 'ticket', label: 'ticket — Movement Ticket'},
  {value: 'pn', label: 'pn — Mã hàng (PN)'},
  {value: 'item', label: 'item — Mã hàng (ITEM)'},
  {value: 'qty', label: 'qty — Số lượng (Qty pcs)'},
  {value: 'cdsNo', label: 'cdsNo — Số CDS / Booking'},
  {value: 'trackingNo', label: 'trackingNo — Tracking No.'},
  {value: 'truckNo', label: 'truckNo — Số xe (Truck No.)'},
  {value: 'custom', label: 'custom — Trường tùy chỉnh'},
];

const DEFAULT_DELIVERER_NAME = 'Fushan Technology ( Viet Nam) LLC';
const DEFAULT_DELIVERER_ADDRESS =
  'Road 6 No.8, VSIP Bac Ninh Industrial, Phu Chan Commune, Tu Son Town, Bac Ninh City, Viet Nam';
const DEFAULT_REMARK_TEXT =
  'Ghi chú/ Remark: Hàng nguyên đai, nguyên kiện (Cargo was deliveried under seal & intact packages)';

const CARRIER_SEED_META = [
  {
    id: 'dgf',
    formType: 'dgf',
    displayName: 'DGF',
    templateFile: '2. DGF biên bản giao hàng.xlsx',
    matchKeywords: 'DGF, DHL Global Forwarding',
    syncStatus: 'synced',
    unitLabel: 'Pallet',
    v1Note: 'Mẫu gốc nhập từ hệ thống mặc định',
    v2Note: 'Chuẩn hóa độ rộng cột PN và Movement Ticket',
    v2Date: '18/12/2026 09:15',
    v1Date: '02/11/2026 14:20',
    v2Author: 'Lê Quang Thái',
    v1Author: 'Hệ thống',
    v2Source: 'Sửa tay',
  },
  {
    id: 'dsv',
    formType: 'dsv',
    displayName: 'DSV',
    templateFile: 'DSV delivery note.xlsx',
    matchKeywords: 'DSV, DSV Air & Sea',
    syncStatus: 'synced',
    unitLabel: 'Pallet',
    v1Note: 'Mẫu gốc DSV delivery note',
    v2Note: 'Cập nhật khung xác nhận chứng từ kèm theo',
    v2Date: '15/12/2026 16:40',
    v1Date: '02/11/2026 14:22',
    v2Author: 'Nguyễn Minh Hạnh',
    v1Author: 'Hệ thống',
    v2Source: 'Upload Excel',
  },
  {
    id: 'nippon',
    formType: 'nippon',
    displayName: 'Nippon Express',
    templateFile: 'Nippon BBGH.xlsx',
    matchKeywords: 'Nippon, Nippon Express, NEVN',
    syncStatus: 'pending',
    unitLabel: 'Pallet',
    v1Note: 'Mẫu gốc Nippon BBGH (chưa có lưu ý kiện hàng)',
    v2Note: 'Thêm cột BOX và ghi chú tình trạng pallet nhựa',
    v2Date: '27/12/2026 10:05',
    v1Date: '01/11/2026 08:30',
    v2Author: 'Lê Quang Thái',
    v1Author: 'Hệ thống',
    v2Source: 'Upload Excel',
  },
  {
    id: 'jusda',
    formType: 'jusda',
    displayName: 'JUSDA EXPRESS',
    templateFile: 'JUSDA Express.xlsx',
    matchKeywords: 'JUSDA, JUSDA EXPRESS',
    syncStatus: 'synced',
    unitLabel: 'Pallet',
    v1Note: 'Mẫu gốc JUSDA Express',
    v2Note: 'Hiển thị tiêu đề cột MÃ HÀNG và CDS No.',
    v2Date: '10/12/2026 11:30',
    v1Date: '03/11/2026 09:10',
    v2Author: 'Trần Quốc Bảo',
    v1Author: 'Hệ thống',
    v2Source: 'Sửa tay',
  },
  {
    id: 'itl',
    formType: 'itl',
    displayName: 'FedEx / ITL',
    templateFile: 'ITL Express.xlsx',
    matchKeywords: 'ITL, ITL EXPRESS, FedEx',
    syncStatus: 'pending',
    unitLabel: 'Pallet',
    v1Note: 'Mẫu gốc ITL Express',
    v2Note: 'Bổ sung cột Tracking No. và đổi vai trò ký Logistics',
    v2Date: '26/12/2026 15:12',
    v1Date: '04/11/2026 10:00',
    v2Author: 'Lê Quang Thái',
    v1Author: 'Hệ thống',
    v2Source: 'Upload Excel',
  },
  {
    id: 'dhl',
    formType: 'dhl',
    displayName: 'DHL EXPRESS',
    templateFile: 'DHL Express.xlsx',
    matchKeywords: 'DHL, DHL EXPRESS',
    syncStatus: 'synced',
    unitLabel: 'CTNs',
    v1Note: 'Mẫu gốc DHL Express',
    v2Note: 'Tối ưu độ rộng cột CDS No. và PN',
    v2Date: '12/12/2026 13:50',
    v1Date: '05/11/2026 16:00',
    v2Author: 'Phạm Thu Trang',
    v1Author: 'Hệ thống',
    v2Source: 'Sửa tay',
  },
];

let colIdSeq = 1;
export function nextColumnId() {
  colIdSeq += 1;
  return `col-${colIdSeq}`;
}

function htmlToMultiline(html) {
  return String(html || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/\r/g, '');
}

function multilineToHtml(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\n/g, '<br>');
}

export function cloneConfig(cfg) {
  return {
    ...cfg,
    columns: (cfg.columns || []).map((col) => ({...col})),
  };
}

function buildConfigFromLayout(seed) {
  const layout =
    DELIVERY_NOTE_LAYOUTS[seed.formType] || DELIVERY_NOTE_LAYOUTS.nippon;
  const meta = FORM_METADATA[seed.formType] || FORM_METADATA.nippon;
  const hasWeight = (layout.quantityCells || []).some(
    (c) => c.type === 'weight',
  );

  return {
    displayName: seed.displayName,
    templateFile: seed.templateFile,
    matchKeywords: seed.matchKeywords,
    delivererName: DEFAULT_DELIVERER_NAME,
    delivererAddress: DEFAULT_DELIVERER_ADDRESS,
    unitLabel: seed.unitLabel || 'Pallet',
    warehouseLabel: layout.warehouseLabel || 'Warehouse',
    signatureCarrier: meta.signatureCarrier || seed.displayName,
    showAttachmentConfirmation: Boolean(layout.showAttachmentConfirmation),
    showWeightColumn: hasWeight,
    remarkText: DEFAULT_REMARK_TEXT,
    damageNote: htmlToMultiline(layout.damageNote || ''),
    columns: layout.columns.map((col, idx) => ({
      id: nextColumnId(),
      key: col.key || 'custom',
      label: htmlToMultiline(col.label),
      width: Number(layout.widths[idx] ?? 10),
    })),
  };
}

function buildV1Config(v2Config, formType) {
  const v1 = cloneConfig(v2Config);
  if (formType === 'nippon') {
    v1.columns = v1.columns.filter((c) => c.key !== 'box');
    v1.damageNote = '';
    const even = Math.floor(100 / Math.max(1, v1.columns.length));
    v1.columns = v1.columns.map((c, idx) => ({
      ...c,
      width:
        idx === v1.columns.length - 1
          ? 100 - even * (v1.columns.length - 1)
          : even,
    }));
  } else if (formType === 'itl') {
    v1.warehouseLabel = 'Warehouse';
    v1.columns = v1.columns.filter((c) => c.key !== 'trackingNo');
    const even = Math.floor(100 / Math.max(1, v1.columns.length));
    v1.columns = v1.columns.map((c, idx) => ({
      ...c,
      width:
        idx === v1.columns.length - 1
          ? 100 - even * (v1.columns.length - 1)
          : even,
    }));
  } else if (v1.columns.length > 2) {
    v1.showAttachmentConfirmation = false;
  }
  return v1;
}

export function createInitialTemplateGroups() {
  return CARRIER_SEED_META.map((seed) => {
    const v2Config = buildConfigFromLayout(seed);
    const v1Config = buildV1Config(v2Config, seed.formType);

    return {
      id: seed.id,
      formType: seed.formType,
      name: seed.displayName,
      templateFile: seed.templateFile,
      syncStatus: seed.syncStatus,
      activeVersion: 2,
      versions: [
        {
          version: 2,
          source: seed.v2Source,
          createdAt: seed.v2Date,
          author: seed.v2Author,
          note: seed.v2Note,
          config: v2Config,
        },
        {
          version: 1,
          source: 'Mặc định',
          createdAt: seed.v1Date,
          author: seed.v1Author,
          note: seed.v1Note,
          config: v1Config,
        },
      ],
    };
  });
}

export function configToLayoutOverride(config, baseFormType = 'nippon') {
  if (!config) return null;
  const baseLayout =
    DELIVERY_NOTE_LAYOUTS[baseFormType] || DELIVERY_NOTE_LAYOUTS.nippon;
  const cols = config.columns?.length
    ? config.columns
    : [{id: 'fallback', key: 'no', label: 'No.', width: 100}];
  const colCount = cols.length;

  const labelSpan = Math.min(3, Math.max(1, colCount - 2));
  const unitSpan = Math.min(1, Math.max(1, colCount - labelSpan));
  const restSpan = Math.max(0, colCount - labelSpan - unitSpan);
  const quantityCells = [{type: 'label', span: labelSpan}];
  if (unitSpan > 0) quantityCells.push({type: 'unit', span: unitSpan});
  if (restSpan > 0) {
    quantityCells.push({
      type: config.showWeightColumn ? 'weight' : 'blank',
      span: restSpan,
    });
  }

  return {
    ...baseLayout,
    columns: cols.map((col) => ({
      key: col.key === 'custom' ? 'item' : col.key,
      label: multilineToHtml(col.label || col.key),
    })),
    widths: cols.map((col) => {
      const w = Number(col.width);
      return Number.isFinite(w) && w > 0 ? w : 10;
    }),
    quantityCells,
    showAttachmentConfirmation: Boolean(config.showAttachmentConfirmation),
    attachmentLabelSpan: Math.min(4, Math.max(2, colCount - 2)),
    attachmentOptionSpan: Math.max(1, Math.floor(Math.min(4, colCount - 2) / 2)),
    remarkPosition: 'after-grid',
    remarkText: config.remarkText ?? DEFAULT_REMARK_TEXT,
    damageNote: config.damageNote ? multilineToHtml(config.damageNote) : '',
    warehouseLabel: config.warehouseLabel || baseLayout.warehouseLabel || 'Warehouse',
    signatureCarrier: config.signatureCarrier,
    delivererName: config.delivererName || DEFAULT_DELIVERER_NAME,
    delivererAddress: config.delivererAddress || DEFAULT_DELIVERER_ADDRESS,
    unitLabelOverride: config.unitLabel || '',
    displayNameOverride: config.displayName || '',
  };
}

export function formatNowTimestamp() {
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  return `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
}
