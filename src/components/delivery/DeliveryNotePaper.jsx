import {forwardRef, useRef} from 'react';
import {DELIVERY_NOTE_LAYOUTS} from '../../constants/carriers';
import {
  dateToInputValue,
  getOperationCellStyleObject,
} from '../../utils/format';

export const DeliveryNotePaper = forwardRef(function DeliveryNotePaper(
  {
    trip,
    layoutOverride,
    defaultSignature,
    selectedCells,
    onSelectCell,
    onFocusEditableCell,
    onContextMenuCell,
    onDoubleClickEditableCell,
    onUpdateTripField,
    onCommitTripFieldHistory,
    onOpenSignature,
  },
  ref,
) {
  const inlineStartValuesRef = useRef({});
  const layout =
    layoutOverride ||
    DELIVERY_NOTE_LAYOUTS[trip.formType] ||
    DELIVERY_NOTE_LAYOUTS.nippon;
  const columnCount = layout.columns.length;
  const titleSpan = Math.max(1, columnCount - 2);
  const displayForwarderName = layout.displayForwarder || trip.forwarder;
  const delivererName =
    layout.delivererName || 'Fushan Technology ( Viet Nam) LLC';
  const delivererAddress =
    layout.delivererAddress ||
    'Road 6 No.8, VSIP Bac Ninh Industrial, Phu Chan Commune, Tu Son Town, Bac Ninh City, Viet Nam';
  const remarkText =
    layout.remarkText ??
    'Ghi chú/ Remark: Hàng nguyên đai, nguyên kiện (Cargo was deliveried under seal & intact packages)';
  const carrierSignature =
    layout.signatureCarrier ||
    trip.signatureCarrier ||
    `${trip.forwarder} EXPRESS`;
  const signatureRoles = layout.signatureRoles || [
    layout.warehouseLabel || 'Warehouse',
    'Security',
    'Driver (Lái xe)',
    'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)',
  ];

  // Expand shipment items per invoice row
  let renderedRowNumber = 0;
  const displayRows = (trip.rows || []).flatMap((row) => {
    const shipmentItems =
      Array.isArray(row.shipmentItems) && row.shipmentItems.length > 0
        ? row.shipmentItems
        : [null];
    return shipmentItems.map((item, itemIndex) => {
      renderedRowNumber += 1;
      const expanded = {
        ...row,
        no: renderedRowNumber,
        pn: item ? item.pn : '',
        item: item ? item.pn : '',
        qty: item ? String(item.qty) : '',
      };
      if (itemIndex > 0) {
        ['plts', 'box', 'loose', 'gps'].forEach((k) => {
          expanded[k] = '';
        });
      }
      return expanded;
    });
  });

  const picRowSpans =
    columnCount >= 7
      ? [2, 2, 2, columnCount - 6]
      : columnCount === 6
        ? [2, 1, 1, 2]
        : columnCount === 5
          ? [1, 1, 1, 2]
          : [1, 1, 1, Math.max(1, columnCount - 3)];

  const renderInlineField = (field, formatKey, type = 'text') => {
    if (trip.isBlank) return '';
    const value =
      field === 'date'
        ? dateToInputValue(trip.dateStr)
        : field === 'time'
          ? trip.timeStr || ''
          : trip[field] || '';
    return (
      <input
        className="dn-inline-input"
        type={type}
        data-trip-field={field}
        value={value}
        aria-label={field}
        onMouseDown={(e) => {
          if (e.shiftKey) e.preventDefault();
        }}
        onFocus={(e) => {
          inlineStartValuesRef.current[field] = e.target.value;
          onFocusEditableCell?.(formatKey);
        }}
        onChange={(e) => onUpdateTripField?.(field, e.target.value)}
        onBlur={(e) => {
          const before = inlineStartValuesRef.current[field];
          delete inlineStartValuesRef.current[field];
          if (before !== undefined && before !== e.target.value) {
            onCommitTripFieldHistory?.(field, before, e.target.value);
          }
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) {
            e.preventDefault();
            e.currentTarget.blur();
          } else if (e.key === 'Escape') {
            const before = inlineStartValuesRef.current[field];
            if (before !== undefined) {
              onUpdateTripField?.(field, before);
              delete inlineStartValuesRef.current[field];
            }
            e.currentTarget.blur();
          }
        }}
      />
    );
  };

  const renderInfoRow = (rowKey, cells) => {
    let col = 0;
    return (
      <tr key={rowKey} data-grid-row-key={rowKey} className="dn-info-row">
        {cells.map(({content, span = 1, className = ''}) => {
          const formatKey = `${rowKey}:${col}`;
          const editableAddress =
            (rowKey === 'deliverer-address' ||
              rowKey === 'forwarder-address') &&
            col >= 2;
          const savedContent = trip.operationCellContents?.[formatKey];
          col += span;
          const isSelected = selectedCells.includes(formatKey);
          const style = getOperationCellStyleObject(trip, formatKey);

          return (
            <td
              key={formatKey}
              colSpan={span > 1 ? span : undefined}
              className={`${className}${editableAddress ? ' dn-inline-edit-cell' : ''}${isSelected ? ' dn-operation-cell-selected' : ''}`.trim()}
              data-format-key={formatKey}
              style={style}
              title={
                editableAddress
                  ? 'Nháy đúp để sửa; chuột phải để định dạng; Ctrl+Z để hoàn tác'
                  : undefined
              }
              onClick={
                editableAddress
                  ? (e) => onSelectCell?.(e, formatKey, e.currentTarget)
                  : undefined
              }
              onContextMenu={
                editableAddress
                  ? (e) => onContextMenuCell?.(e, formatKey, e.currentTarget)
                  : undefined
              }
              onDoubleClick={
                editableAddress
                  ? (e) =>
                      onDoubleClickEditableCell?.(e, formatKey, e.currentTarget)
                  : undefined
              }
            >
              {savedContent !== undefined ? savedContent : content}
            </td>
          );
        })}
      </tr>
    );
  };

  const operationRowsData = [
    {
      key: 'plate',
      cells: [
        {type: 'label', content: 'Biển số xe (License Plate):'},
        {type: 'value', content: renderInlineField('plate', 'plate-1')},
        {type: 'label', content: 'Tên lái xe (Driver):'},
        {type: 'value', content: renderInlineField('driver', 'plate-3')},
      ],
    },
    {
      key: 'seal',
      cells: [
        {type: 'label', content: 'Số seal (Seal No.):'},
        {type: 'value', content: renderInlineField('seal', 'seal-1')},
        {type: 'label', content: "Số điện thoại lái xe (Driver's phone No.):"},
        {type: 'value', content: renderInlineField('phone', 'seal-3', 'tel')},
      ],
    },
    {
      key: 'arrival',
      cells: [
        {type: 'label', content: 'Giờ xe đến Fushan (Time arrival at Fushan):'},
        {type: 'value', content: trip.arrivalTime || ''},
        {type: 'label', content: 'Số CMT lái xe (Driver ID):'},
        {type: 'value', content: renderInlineField('driverId', 'arrival-3')},
      ],
    },
    {
      key: 'loading',
      cells: [
        {
          type: 'label',
          content:
            'Giờ bắt đầu đóng hàng tại Fushan (Truck loading time at Fushan):',
        },
        {type: 'value', content: trip.loadingTime || ''},
        {type: 'label', content: 'Giấy tờ kèm theo (Docs accompanied):'},
        {type: 'value', content: trip.docsAccompanied || ''},
      ],
    },
    {
      key: 'finishing',
      cells: [
        {
          type: 'label',
          content:
            'Giờ đóng hàng xong tại Fushan(Truck finishing handing-over at Fushan):',
          span: 2,
          merged: true,
        },
        {type: 'value', content: trip.finishTime || '', span: 2},
      ],
    },
    {
      key: 'departure',
      cells: [
        {
          type: 'label',
          content: 'Giờ xe xuất phát từ Fushan (Depature time from Fushan):',
          span: 2,
          merged: true,
        },
        {type: 'value', content: trip.departureTime || '', span: 2},
      ],
    },
  ];

  const effectiveWarehouseSig = trip.warehouseSignatureHidden
    ? null
    : trip.warehouseSignatureData
      ? {mode: 'draw', dataUrl: trip.warehouseSignatureData}
      : trip.warehouseSigner
        ? {
            mode: 'text',
            text: trip.warehouseSigner,
            textStyle: trip.warehouseSignerStyle || 'plain',
          }
        : defaultSignature || null;

  return (
    <div className="doc-scroll-box">
      <div className="delivery-note-paper" id="deliveryNotePaper" ref={ref}>
        <table
          className={`dn-table dn-form-${trip.formType || 'nippon'} dn-header-${layout.headerAlignment}`}
        >
          <colgroup>
            {layout.widths.map((w, i) => (
              <col key={i} style={{width: `${w}%`}} />
            ))}
          </colgroup>

          <tbody>
            <tr>
              <td colSpan={titleSpan} className="dn-header-title">
                <div className="dn-fwd-name">{displayForwarderName}</div>
                <div className="dn-doc-name">BIÊN BẢN GIAO NHẬN HÀNG HÓA</div>
                <div className="dn-doc-sub">(CARGO DELIVERY NOTE)</div>
              </td>
              <td colSpan={2} className="dn-gate-box">
                <strong>Xác nhận xe ra cổng</strong>
                <br />
                Ngày (Date): {trip.dateStr}
                <br />
                Giờ (Time): {trip.timeStr}
              </td>
            </tr>

            <tr>
              <td colSpan={columnCount} className="dn-info-cell">
                <div className="dn-info-wrapper">
                  <table className="dn-info-block">
                    <tbody>
                      {renderInfoRow('deliverer', [
                        {
                          content: 'Công ty giao hàng (Deliver):',
                          span: 2,
                          className: 'dn-info-label',
                        },
                        {
                          content: <strong>{delivererName}</strong>,
                          span: Math.max(1, columnCount - 2),
                        },
                      ])}
                      {renderInfoRow('deliverer-address', [
                        {
                          content: 'Địa chỉ (Address):',
                          span: 2,
                          className: 'dn-info-label',
                        },
                        {
                          content: delivererAddress,
                          span: Math.max(1, columnCount - 2),
                        },
                      ])}
                      {renderInfoRow('deliverer-contact', [
                        {
                          content: 'Người đại diện (PIC):',
                          span: picRowSpans[0],
                          className: 'dn-info-label',
                        },
                        {
                          content: trip.delivererPic || '',
                          span: picRowSpans[1],
                        },
                        {
                          content: 'Phone#:',
                          span: picRowSpans[2],
                          className: 'dn-info-label',
                        },
                        {
                          content: trip.delivererPhone || '',
                          span: picRowSpans[3],
                        },
                      ])}
                      {renderInfoRow('forwarder', [
                        {
                          content: 'Công ty giao nhận:',
                          span: 2,
                          className: 'dn-info-label',
                        },
                        {
                          content: <strong>{trip.forwarder}</strong>,
                          span: columnCount - 2,
                        },
                      ])}
                      {renderInfoRow('forwarder-address', [
                        {
                          content: 'Địa chỉ (Adress):',
                          span: 2,
                          className: 'dn-info-label',
                        },
                        {
                          content: trip.forwarderAddress || '',
                          span: columnCount - 2,
                        },
                      ])}
                      {renderInfoRow('forwarder-pic', [
                        {
                          content: 'Người đại diện (PIC):',
                          span: 2,
                          className: 'dn-info-label',
                        },
                        {
                          content: trip.forwarderPic || '',
                          span: columnCount - 2,
                        },
                      ])}
                    </tbody>
                  </table>
                </div>
              </td>
            </tr>

            <tr>
              <td colSpan={columnCount} className="dn-section-bar">
                Chi tiết hàng hóa (Description of goods)
              </td>
            </tr>

            <tr>
              <td colSpan={3} className="dn-commodity-label">
                Tên hàng (Commodity of Name)
              </td>
              <td colSpan={columnCount - 3} className="dn-commodity">
                {trip.commodityLabel || ''}
              </td>
            </tr>

            <tr>
              {layout.quantityCells.map(({type, span}, idx) => {
                if (type === 'label') {
                  return (
                    <td key={idx} colSpan={span} className="dn-total-label">
                      Số lượng (Total Q’ty: PLTs or CTNs/G.W)
                    </td>
                  );
                }
                if (type === 'unit') {
                  return (
                    <td key={idx} colSpan={span} className="dn-total-value">
                      {trip.unitLabel ||
                        (trip.isBlank ? layout.unitLabel || '' : '')}
                    </td>
                  );
                }
                if (type === 'weight') {
                  return (
                    <td key={idx} colSpan={span} className="dn-total-value">
                      KG
                    </td>
                  );
                }
                return (
                  <td key={idx} colSpan={span} className="dn-total-empty">
                    &nbsp;
                  </td>
                );
              })}
            </tr>

            <tr className="dn-grid-header">
              {layout.columns.map((column, cIdx) => (
                <th
                  key={`${column.key}-${cIdx}`}
                  dangerouslySetInnerHTML={{__html: column.label}}
                />
              ))}
            </tr>

            {displayRows.map((row, rIdx) => (
              <tr className="dn-grid-row" key={rIdx}>
                {layout.columns.map((column, cIdx) => (
                  <td key={`${column.key}-${cIdx}`}>{row[column.key] ?? ''}</td>
                ))}
              </tr>
            ))}

            {layout.remarkPosition === 'after-grid' && remarkText && (
              <tr className="dn-remark-row">
                <td colSpan={columnCount}>{remarkText}</td>
              </tr>
            )}

            <tr>
              <td colSpan={columnCount} className="dn-operation-cell">
                <table className="dn-info-block dn-operation-block">
                  <colgroup>
                    <col style={{width: '25%'}} />
                    <col style={{width: '25%'}} />
                    <col style={{width: '25%'}} />
                    <col style={{width: '25%'}} />
                  </colgroup>
                  <tbody>
                    {operationRowsData.map(({key, cells}, rowIndex) => {
                      let col = 0;
                      return (
                        <tr
                          key={key}
                          data-operation-row={key}
                          data-operation-row-index={rowIndex}
                        >
                          {cells.map(
                            (
                              {type, content, span = 1, merged = false},
                              cellIndex,
                            ) => {
                              const formatKey = `${key}-${cellIndex}`;
                              const startColumn = col;
                              col += span;
                              const savedContent =
                                trip.operationCellContents?.[formatKey];
                              const isSelected =
                                selectedCells.includes(formatKey);
                              const style = getOperationCellStyleObject(
                                trip,
                                formatKey,
                              );
                              return (
                                <td
                                  key={formatKey}
                                  colSpan={span > 1 ? span : undefined}
                                  className={`${type === 'label' ? 'dn-info-label' : ''}${merged ? ' dn-operation-merged-label' : ''}${isSelected ? ' dn-operation-cell-selected' : ''}`.trim()}
                                  data-format-key={formatKey}
                                  data-operation-col={startColumn}
                                  data-operation-colspan={span}
                                  style={style}
                                  title="Nhấp để sửa ô nhập liệu; nháy đúp ô thường để sửa; chuột phải hoặc Ctrl+B/I/U để định dạng; Shift+click để chọn nhiều ô; Ctrl+Z để hoàn tác"
                                  onClick={(e) =>
                                    onSelectCell?.(
                                      e,
                                      formatKey,
                                      e.currentTarget,
                                    )
                                  }
                                  onContextMenu={(e) =>
                                    onContextMenuCell?.(
                                      e,
                                      formatKey,
                                      e.currentTarget,
                                    )
                                  }
                                  onDoubleClick={(e) =>
                                    onDoubleClickEditableCell?.(
                                      e,
                                      formatKey,
                                      e.currentTarget,
                                    )
                                  }
                                >
                                  {savedContent !== undefined
                                    ? savedContent
                                    : content}
                                </td>
                              );
                            },
                          )}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </td>
            </tr>

            {layout.damageNote && (
              <tr className="dn-damage-note">
                <td
                  colSpan={columnCount}
                  dangerouslySetInnerHTML={{__html: layout.damageNote}}
                />
              </tr>
            )}

            <tr>
              <td colSpan={columnCount} className="dn-signature-cell">
                <table className="dn-signature-table">
                  <thead>
                    <tr>
                      <td colSpan={2}>Fushan Technology ( Viet Nam) LLC</td>
                      <td>{carrierSignature}</td>
                      <td>ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)</td>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      {signatureRoles.slice(0, 3).map((role) => (
                        <td key={role}>
                          {role}
                          <br />
                          (Ký &amp; ghi rõ họ tên)
                        </td>
                      ))}
                      <td>(Ký &amp; ghi rõ họ tên)</td>
                    </tr>
                    <tr className="dn-signature-space">
                      <td
                        className="dn-warehouse-signature"
                        title="Nháy đúp để vẽ hoặc nhập tên xác nhận kho"
                        onDoubleClick={onOpenSignature}
                      >
                        {effectiveWarehouseSig?.mode === 'draw' &&
                        effectiveWarehouseSig.dataUrl ? (
                          <img
                            className="dn-signature-image"
                            src={effectiveWarehouseSig.dataUrl}
                            alt="Chữ ký kho"
                          />
                        ) : effectiveWarehouseSig?.mode === 'text' &&
                          effectiveWarehouseSig.text ? (
                          <span
                            className={`dn-signature-text${effectiveWarehouseSig.textStyle === 'italic' ? ' is-italic' : ''}`}
                          >
                            {effectiveWarehouseSig.text}
                          </span>
                        ) : (
                          ''
                        )}
                      </td>
                      <td>{trip.securitySigner || ''}</td>
                      <td>{trip.driverSignature || ''}</td>
                      <td>{trip.receiverSignature || ''}</td>
                    </tr>
                    <tr className="dn-signature-date">
                      <td>Ngày (Date): {trip.dateStr}</td>
                      <td />
                      <td>Date:</td>
                      <td>Date:</td>
                    </tr>
                  </tbody>
                </table>
              </td>
            </tr>

            {layout.showAttachmentConfirmation && (
              <>
                <tr className="dn-attachment-heading">
                  <td colSpan={layout.attachmentLabelSpan}>
                    Hàng có kèm theo chứng từ hay không?
                    <br />
                    (Is there any documents attached with cargo?)
                  </td>
                  <td
                    colSpan={columnCount - layout.attachmentLabelSpan}
                    rowSpan={2}
                  />
                </tr>
                <tr className="dn-attachment-options">
                  <td colSpan={layout.attachmentOptionSpan}>
                    <strong>Yes (Có)</strong>
                    <br />
                    Driver/Lái xe
                    <br />
                    (Ký &amp; ghi rõ họ tên)
                  </td>
                  <td colSpan={layout.attachmentOptionSpan}>
                    <strong>No (Không)</strong>
                    <br />
                    Driver/Lái xe
                    <br />
                    (Ký &amp; ghi rõ họ tên)
                  </td>
                </tr>
              </>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
});
