import {
  Calendar,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  X,
} from 'lucide-react';
import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {createPortal} from 'react-dom';
import {
  addMonths,
  buildCalendarCells,
  computePopoverPlacement,
  formatDisplayDateVi,
  getTodayIsoLocal,
  isIsoDateDisabled,
  MONTH_LABELS_VI,
  parseIsoDate,
  WEEKDAY_LABELS_VI,
} from '../../utils/dateTimeHelpers';

export function DatePicker({
  id,
  name,
  value = '',
  onChange,
  placeholder = 'Chọn ngày...',
  disabled = false,
  allowClear = true,
  min = '',
  max = '',
  size = 'default', // 'default' | 'compact'
  className = '',
  ariaLabel,
}) {
  const triggerRef = useRef(null);
  const menuRef = useRef(null);

  const [open, setOpen] = useState(false);
  const [visible, setVisible] = useState(false);
  const [mode, setMode] = useState('date'); // 'date' | 'month'
  const [menuStyle, setMenuStyle] = useState(null);

  const todayIso = useMemo(() => getTodayIsoLocal(), []);
  const selectedParsed = useMemo(() => parseIsoDate(value), [value]);
  const [viewYear, setViewYear] = useState(() => {
    const base = parseIsoDate(value) || parseIsoDate(todayIso);
    return base.year;
  });
  const [viewMonth, setViewMonth] = useState(() => {
    const base = parseIsoDate(value) || parseIsoDate(todayIso);
    return base.month;
  });

  const displayValue = useMemo(() => formatDisplayDateVi(value), [value]);
  const todayDisabled = isIsoDateDisabled(todayIso, {minIso: min, maxIso: max});

  const cells = useMemo(
    () =>
      buildCalendarCells(viewYear, viewMonth, {
        selectedIso: value,
        todayIso,
        minIso: min,
        maxIso: max,
      }),
    [viewYear, viewMonth, value, todayIso, min, max],
  );

  const computePosition = useCallback(() => {
    const trigger = triggerRef.current;
    if (!trigger) return;
    const rect = trigger.getBoundingClientRect();
    setMenuStyle(
      computePopoverPlacement(rect, {
        popoverWidth: 292,
        popoverHeight: 332,
        viewportW: window.innerWidth,
        viewportH: window.innerHeight,
      }),
    );
  }, []);

  const closeMenu = useCallback(() => {
    setVisible(false);
    setOpen(false);
    setMode('date');
  }, []);

  const openMenu = useCallback(() => {
    if (disabled) return;
    const base = selectedParsed || parseIsoDate(todayIso);
    setViewYear(base.year);
    setViewMonth(base.month);
    setMode('date');
    computePosition();
    setOpen(true);
    requestAnimationFrame(() => setVisible(true));
  }, [disabled, selectedParsed, todayIso, computePosition]);

  useEffect(() => {
    if (!open) return undefined;
    const handleOutside = (e) => {
      if (
        triggerRef.current?.contains(e.target) ||
        menuRef.current?.contains(e.target)
      ) {
        return;
      }
      closeMenu();
    };
    const handleKey = (e) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        closeMenu();
        triggerRef.current?.focus();
      }
    };
    const handleReposition = (e) => {
      if (menuRef.current?.contains(e.target)) return;
      computePosition();
    };
    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleKey, true);
    window.addEventListener('resize', handleReposition);
    window.addEventListener('scroll', handleReposition, true);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleKey, true);
      window.removeEventListener('resize', handleReposition);
      window.removeEventListener('scroll', handleReposition, true);
    };
  }, [open, closeMenu, computePosition]);

  const handleShiftMonth = (delta) => {
    const next = addMonths(viewYear, viewMonth, delta);
    setViewYear(next.year);
    setViewMonth(next.month);
  };

  const handleSelectIso = (iso) => {
    if (isIsoDateDisabled(iso, {minIso: min, maxIso: max})) return;
    onChange?.(iso);
    closeMenu();
    triggerRef.current?.focus();
  };

  const handleClear = (e) => {
    e.stopPropagation();
    onChange?.('');
    if (open) closeMenu();
  };

  return (
    <>
      <button
        ref={triggerRef}
        id={id}
        name={name}
        type="button"
        disabled={disabled}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-label={ariaLabel}
        className={`ui-picker-trigger is-${size}${open ? ' is-open' : ''}${displayValue ? ' has-value' : ''}${className ? ` ${className}` : ''}`}
        onClick={() => (open ? closeMenu() : openMenu())}
      >
        <span className="ui-picker-value">
          {displayValue ? (
            <span className="ui-picker-text">{displayValue}</span>
          ) : (
            <span className="ui-picker-placeholder">{placeholder}</span>
          )}
        </span>
        <span className="ui-picker-suffix">
          {allowClear && displayValue && !disabled && (
            <span
              role="button"
              tabIndex={-1}
              aria-label="Xóa ngày"
              className="ui-picker-clear"
              onClick={handleClear}
            >
              <X size={12} aria-hidden="true" />
            </span>
          )}
          <Calendar size={14} className="ui-picker-icon" aria-hidden="true" />
        </span>
      </button>

      {open &&
        menuStyle &&
        createPortal(
          <div
            ref={menuRef}
            role="dialog"
            aria-label="Chọn ngày"
            className={`ui-dtp-popover ui-datepicker-popover${visible ? ' is-visible' : ''}`}
            style={{
              left: menuStyle.left,
              top: menuStyle.top,
              bottom: menuStyle.bottom,
              width: menuStyle.width,
              transformOrigin: menuStyle.transformOrigin,
            }}
          >
            <div className="ui-dp-header">
              <div className="ui-dp-nav-group">
                <button
                  type="button"
                  className="ui-dp-nav-btn"
                  aria-label="Năm trước"
                  onClick={() => setViewYear((y) => Math.max(1900, y - 1))}
                >
                  <ChevronsLeft size={14} />
                </button>
                {mode === 'date' && (
                  <button
                    type="button"
                    className="ui-dp-nav-btn"
                    aria-label="Tháng trước"
                    onClick={() => handleShiftMonth(-1)}
                  >
                    <ChevronLeft size={14} />
                  </button>
                )}
              </div>

              <button
                type="button"
                className="ui-dp-title-btn"
                onClick={() => setMode((m) => (m === 'date' ? 'month' : 'date'))}
                title={mode === 'date' ? 'Chọn nhanh tháng' : 'Quay lại lịch ngày'}
              >
                {mode === 'date'
                  ? `${MONTH_LABELS_VI[viewMonth - 1]}, ${viewYear}`
                  : `Năm ${viewYear}`}
              </button>

              <div className="ui-dp-nav-group">
                {mode === 'date' && (
                  <button
                    type="button"
                    className="ui-dp-nav-btn"
                    aria-label="Tháng sau"
                    onClick={() => handleShiftMonth(1)}
                  >
                    <ChevronRight size={14} />
                  </button>
                )}
                <button
                  type="button"
                  className="ui-dp-nav-btn"
                  aria-label="Năm sau"
                  onClick={() => setViewYear((y) => Math.min(2199, y + 1))}
                >
                  <ChevronsRight size={14} />
                </button>
              </div>
            </div>

            {mode === 'month' ? (
              <div className="ui-dp-month-grid" role="grid">
                {MONTH_LABELS_VI.map((label, idx) => {
                  const mNum = idx + 1;
                  const isActive =
                    viewMonth === mNum &&
                    (!selectedParsed || selectedParsed.year === viewYear);
                  return (
                    <button
                      key={label}
                      type="button"
                      className={`ui-dp-month-cell${isActive ? ' is-selected' : ''}`}
                      onClick={() => {
                        setViewMonth(mNum);
                        setMode('date');
                      }}
                    >
                      {label}
                    </button>
                  );
                })}
              </div>
            ) : (
              <>
                <div className="ui-dp-weekdays" aria-hidden="true">
                  {WEEKDAY_LABELS_VI.map((w) => (
                    <span key={w}>{w}</span>
                  ))}
                </div>
                <div className="ui-dp-grid" role="grid">
                  {cells.map((cell) => (
                    <button
                      key={cell.iso}
                      type="button"
                      disabled={cell.disabled}
                      aria-selected={cell.isSelected}
                      aria-current={cell.isToday ? 'date' : undefined}
                      className={`ui-dp-day${cell.inMonth ? '' : ' is-outside'}${cell.isToday ? ' is-today' : ''}${cell.isSelected ? ' is-selected' : ''}`}
                      onClick={() => handleSelectIso(cell.iso)}
                    >
                      {cell.day}
                    </button>
                  ))}
                </div>
              </>
            )}

            <div className="ui-dtp-footer">
              <button
                type="button"
                className="ui-dtp-link-btn"
                disabled={todayDisabled}
                onClick={() => handleSelectIso(todayIso)}
              >
                Hôm nay
              </button>
              {allowClear && displayValue && (
                <button
                  type="button"
                  className="ui-dtp-link-btn is-muted"
                  onClick={handleClear}
                >
                  Xóa
                </button>
              )}
            </div>
          </div>,
          document.body,
        )}
    </>
  );
}
