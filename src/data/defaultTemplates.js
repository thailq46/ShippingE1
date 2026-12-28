import {
  CARRIER_META,
  DELIVERY_NOTE_LAYOUTS,
  FORM_METADATA,
} from '../constants/carriers';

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

export const DEFAULT_DELIVERER_NAME = 'Fushan Technology ( Viet Nam) LLC';
export const DEFAULT_DELIVERER_ADDRESS =
  'Road 6 No.8, VSIP Bac Ninh Industrial, Phu Chan Commune, Tu Son Town, Bac Ninh City, Viet Nam';
export const DEFAULT_REMARK_TEXT =
  'Ghi chú/ Remark: Hàng nguyên đai, nguyên kiện (Cargo was deliveried under seal & intact packages)';
export const DEFAULT_SIGNATURE_ROLES = [
  'Warehouse',
  'Security',
  'Driver (Lái xe)',
  'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)',
];

const SEED_KEYWORDS = {
  nippon: ['nippon', 'nippon express'],
  dgf: ['dgf', 'dhl global forwarding'],
  dsv: ['dsv', 'dsv air & sea'],
  jusda: ['jusda', 'jusda express'],
  itl: ['itl', 'itl express', 'fedex'],
  dhl: ['dhl', 'dhl express'],
};

const SEED_ORDER = ['dgf', 'dsv', 'nippon', 'jusda', 'itl', 'dhl'];

export function htmlBreaksToNewline(value) {
  return String(value || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/\r/g, '');
}

export function newlineToHtmlBreaks(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\n/g, '<br>');
}

export function cloneSchema(schema) {
  return {
    ...schema,
    columns: (schema?.columns || []).map((col) => ({...col})),
    quantityCells: (schema?.quantityCells || []).map((cell) => ({...cell})),
    signatureRoles: Array.isArray(schema?.signatureRoles)
      ? [...schema.signatureRoles]
      : [...DEFAULT_SIGNATURE_ROLES],
  };
}

export function rebuildQuantityCells(columns, showWeightColumn = true) {
  const colCount = Math.max(1, (columns || []).length);
  if (colCount <= 2) {
    return [{type: 'label', span: colCount}];
  }
  const labelSpan = Math.min(3, Math.max(1, colCount - 2));
  const unitSpan = Math.min(1, Math.max(1, colCount - labelSpan));
  const restSpan = Math.max(0, colCount - labelSpan - unitSpan);
  const cells = [{type: 'label', span: labelSpan}];
  if (unitSpan > 0) cells.push({type: 'unit', span: unitSpan});
  if (restSpan > 0) {
    cells.push({
      type: showWeightColumn ? 'weight' : 'blank',
      span: restSpan,
    });
  }
  return cells;
}

export function buildDefaultSeedData() {
  const nowIso = new Date().toISOString();
  const families = [];
  const versions = [];

  SEED_ORDER.forEach((familyId) => {
    const layout = DELIVERY_NOTE_LAYOUTS[familyId];
    const meta = FORM_METADATA[familyId];
    if (!layout || !meta) return;

    const carrierMeta = CARRIER_META.find(
      (c) => c.key.toLowerCase() === meta.forwarder.toLowerCase(),
    );
    const displayName = carrierMeta?.pillLabel || meta.displayForwarder || meta.forwarder;
    const activeVersionId = `${familyId}_v1`;
    const warehouseLabel = layout.warehouseLabel || 'Warehouse';
    const hasWeightColumn = (layout.quantityCells || []).some(
      (c) => c.type === 'weight',
    );
    const unitLabel = familyId === 'dhl' ? 'CTNs' : 'Pallet';

    families.push({
      familyId,
      name: displayName,
      matchKeywords: SEED_KEYWORDS[familyId] || [meta.forwarder.toLowerCase()],
      activeVersionId,
      latestVersion: 1,
      updatedAt: nowIso,
      syncStatus: 'local',
    });

    const rawWidths = layout.columns.map((_, idx) =>
      Number(layout.widths[idx] ?? 10),
    );
    const widthSum = rawWidths.reduce((s, w) => s + w, 0);
    const normalizedWidths =
      widthSum === 100
        ? rawWidths
        : (() => {
            const scaled = rawWidths.map((w) =>
              Math.max(4, Math.round((w / widthSum) * 100)),
            );
            const diff = 100 - scaled.reduce((s, w) => s + w, 0);
            if (diff !== 0) {
              let maxIdx = 0;
              for (let i = 1; i < scaled.length; i += 1) {
                if (scaled[i] > scaled[maxIdx]) maxIdx = i;
              }
              scaled[maxIdx] = Math.max(4, scaled[maxIdx] + diff);
            }
            return scaled;
          })();

    versions.push({
      versionId: activeVersionId,
      familyId,
      version: 1,
      sourceType: 'default',
      changeNote: 'Mẫu mặc định khởi tạo từ hệ thống',
      createdBy: 'Hệ thống',
      createdAt: nowIso,
      schema: {
        formType: familyId,
        displayForwarder: displayName,
        templateFile: meta.templateFile,
        signatureCarrier: meta.signatureCarrier || meta.forwarder,
        delivererName: DEFAULT_DELIVERER_NAME,
        delivererAddress: DEFAULT_DELIVERER_ADDRESS,
        headerAlignment: layout.headerAlignment || 'center',
        columns: layout.columns.map((col, idx) => ({
          key: col.key,
          label: htmlBreaksToNewline(col.label),
          width: normalizedWidths[idx],
        })),
        quantityCells: layout.quantityCells.map((cell) => ({...cell})),
        showWeightColumn: hasWeightColumn,
        unitLabel,
        metricKey: 'plts',
        metricLabel: 'Pallet',
        remarkPosition: layout.remarkPosition || 'after-grid',
        remarkText: DEFAULT_REMARK_TEXT,
        damageNote: htmlBreaksToNewline(layout.damageNote || ''),
        warehouseLabel,
        signatureRoles: [
          warehouseLabel,
          'Security',
          'Driver (Lái xe)',
          'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)',
        ],
        showAttachmentConfirmation: Boolean(layout.showAttachmentConfirmation),
        attachmentLabelSpan: layout.attachmentLabelSpan || 4,
        attachmentOptionSpan: layout.attachmentOptionSpan || 2,
      },
      rawFileUrl: '',
      rawFile: null,
      syncStatus: 'local',
    });
  });

  return {families, versions};
}

export function slugifyFamilyId(name) {
  const slug = String(name || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return slug || `carrier-${Date.now()}`;
}

export function normalizeSchemaForRender(schema, fallbackFormType = 'nippon') {
  if (!schema) return null;
  const columns =
    Array.isArray(schema.columns) && schema.columns.length > 0
      ? schema.columns
      : [{key: 'no', label: 'No.', width: 100}];
  const colCount = columns.length;
  const showWeight =
    typeof schema.showWeightColumn === 'boolean'
      ? schema.showWeightColumn
      : (schema.quantityCells || []).some((c) => c.type === 'weight');

  const qtySpanTotal = (schema.quantityCells || []).reduce(
    (sum, c) => sum + (Number(c.span) || 0),
    0,
  );
  const quantityCells =
    qtySpanTotal === colCount
      ? schema.quantityCells
      : rebuildQuantityCells(columns, showWeight);

  const attLabel = Math.min(
    Math.max(2, schema.attachmentLabelSpan || 4),
    Math.max(2, colCount - 2),
  );
  const attOpt = Math.max(1, Math.floor(attLabel / 2));

  return {
    formType: schema.formType || fallbackFormType,
    displayForwarder: schema.displayForwarder || '',
    templateFile: schema.templateFile || schema.displayForwarder || '',
    signatureCarrier: schema.signatureCarrier || schema.displayForwarder || '',
    delivererName: schema.delivererName || DEFAULT_DELIVERER_NAME,
    delivererAddress: schema.delivererAddress || DEFAULT_DELIVERER_ADDRESS,
    headerAlignment: schema.headerAlignment || 'center',
    columns: columns.map((col) => ({
      key: col.key === 'custom' ? 'item' : col.key,
      label: newlineToHtmlBreaks(col.label || col.key),
    })),
    widths: columns.map((col) => {
      const w = Number(col.width);
      return Number.isFinite(w) && w > 0 ? w : 10;
    }),
    quantityCells,
    showWeightColumn: showWeight,
    unitLabel: schema.unitLabel || 'Pallet',
    metricKey: schema.metricKey || 'plts',
    metricLabel: schema.metricLabel || schema.unitLabel || 'Pallet',
    remarkPosition: schema.remarkPosition || 'after-grid',
    remarkText: schema.remarkText ?? DEFAULT_REMARK_TEXT,
    damageNote: schema.damageNote
      ? newlineToHtmlBreaks(schema.damageNote)
      : '',
    warehouseLabel: schema.warehouseLabel || 'Warehouse',
    signatureRoles:
      Array.isArray(schema.signatureRoles) && schema.signatureRoles.length >= 4
        ? [
            schema.warehouseLabel || schema.signatureRoles[0],
            ...schema.signatureRoles.slice(1, 4),
          ]
        : [
            schema.warehouseLabel || 'Warehouse',
            'Security',
            'Driver (Lái xe)',
            'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)',
          ],
    showAttachmentConfirmation: Boolean(schema.showAttachmentConfirmation),
    attachmentLabelSpan: attLabel,
    attachmentOptionSpan: attOpt,
  };
}

export function buildBlankSchema(name) {
  const columns = [
    {key: 'no', label: 'No.', width: 8},
    {key: 'dnn', label: 'DNN', width: 16},
    {key: 'plts', label: 'PLTS', width: 10},
    {key: 'inv', label: 'Invoice', width: 16},
    {key: 'ticket', label: 'MOVEMENT\nTICKET', width: 16},
    {key: 'pn', label: 'PN', width: 22},
    {key: 'qty', label: 'Qty\npcs', width: 12},
  ];
  return {
    formType: 'nippon',
    displayForwarder: name,
    templateFile: `${name}.xlsx`,
    signatureCarrier: name,
    delivererName: DEFAULT_DELIVERER_NAME,
    delivererAddress: DEFAULT_DELIVERER_ADDRESS,
    headerAlignment: 'center',
    columns,
    quantityCells: rebuildQuantityCells(columns, true),
    showWeightColumn: true,
    unitLabel: 'Pallet',
    metricKey: 'plts',
    metricLabel: 'Pallet',
    remarkPosition: 'after-grid',
    remarkText: DEFAULT_REMARK_TEXT,
    damageNote: '',
    warehouseLabel: 'Warehouse',
    signatureRoles: [...DEFAULT_SIGNATURE_ROLES],
    showAttachmentConfirmation: true,
    attachmentLabelSpan: 4,
    attachmentOptionSpan: 2,
  };
}
