import {Clock, X} from 'lucide-react';
import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {createPortal} from 'react-dom';
import {
  buildHourOptions,
  buildMinuteOptions,
  computePopoverPlacement,
  formatTime24,
  getNowTime24Local,
  parseTime24,
} from '../../utils/dateTimeHelpers';

export function TimePicker({
  id,
  name,
  value = '',
  onChange,
  placeholder = 'Chọn giờ...',
  disabled = false,
  allowClear = true,
  minuteStep = 1,
  size = 'default', // 'default' | 'compact'
  className = '',
  ariaLabel,
}) {
  const triggerRef = useRef(null);
  const menuRef = useRef(null);
  const activeHourRef = useRef(null);
  const activeMinuteRef = useRef(null);

  const [open, setOpen] = useState(false);
  const [visible, setVisible] = useState(false);
  const [menuStyle, setMenuStyle] = useState(null);

  const parsed = useMemo(() => parseTime24(value), [value]);
  const displayValue = parsed ? formatTime24(parsed.hour, parsed.minute) : '';

  const hours = useMemo(() => buildHourOptions(), []);
  const minutes = useMemo(() => buildMinuteOptions(minuteStep), [minuteStep]);

  const computePosition = useCallback(() => {
    const trigger = triggerRef.current;
    if (!trigger) return;
    const rect = trigger.getBoundingClientRect();
    setMenuStyle(
      computePopoverPlacement(rect, {
        popoverWidth: Math.max(188, Math.min(rect.width, 212)),
        popoverHeight: 296,
        viewportW: window.innerWidth,
        viewportH: window.innerHeight,
      }),
    );
  }, []);

  const closeMenu = useCallback(() => {
    setVisible(false);
    setOpen(false);
  }, []);

  const openMenu = useCallback(() => {
    if (disabled) return;
    computePosition();
    setOpen(true);
    requestAnimationFrame(() => setVisible(true));
  }, [disabled, computePosition]);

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

  useEffect(() => {
    if (!open) return;
    const timer = window.setTimeout(() => {
      activeHourRef.current?.scrollIntoView({block: 'center'});
      activeMinuteRef.current?.scrollIntoView({block: 'center'});
    }, 24);
    return () => window.clearTimeout(timer);
  }, [open]);

  const selectHour = (hStr) => {
    const nextMin = parsed ? parsed.minute : 0;
    onChange?.(formatTime24(Number(hStr), nextMin));
  };

  const selectMinute = (mStr) => {
    const nextHour = parsed ? parsed.hour : 8;
    onChange?.(formatTime24(nextHour, Number(mStr)));
  };

  const handleNow = () => {
    onChange?.(getNowTime24Local(new Date(), minuteStep));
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
            <span className="ui-picker-text is-tabular">{displayValue}</span>
          ) : (
            <span className="ui-picker-placeholder">{placeholder}</span>
          )}
        </span>
        <span className="ui-picker-suffix">
          {allowClear && displayValue && !disabled && (
            <span
              role="button"
              tabIndex={-1}
              aria-label="Xóa giờ"
              className="ui-picker-clear"
              onClick={handleClear}
            >
              <X size={12} aria-hidden="true" />
            </span>
          )}
          <Clock size={14} className="ui-picker-icon" aria-hidden="true" />
        </span>
      </button>

      {open &&
        menuStyle &&
        createPortal(
          <div
            ref={menuRef}
            role="dialog"
            aria-label="Chọn giờ"
            className={`ui-dtp-popover ui-timepicker-popover${visible ? ' is-visible' : ''}`}
            style={{
              left: menuStyle.left,
              top: menuStyle.top,
              bottom: menuStyle.bottom,
              width: menuStyle.width,
              transformOrigin: menuStyle.transformOrigin,
            }}
          >
            <div className="ui-tp-cols-head" aria-hidden="true">
              <span>Giờ</span>
              <span>Phút</span>
            </div>
            <div className="ui-tp-cols">
              <div className="ui-tp-col" role="listbox" aria-label="Giờ">
                {hours.map((hStr) => {
                  const isSelected = parsed && Number(hStr) === parsed.hour;
                  return (
                    <button
                      key={hStr}
                      ref={isSelected ? activeHourRef : null}
                      type="button"
                      role="option"
                      aria-selected={Boolean(isSelected)}
                      className={`ui-tp-cell${isSelected ? ' is-selected' : ''}`}
                      onClick={() => selectHour(hStr)}
                    >
                      {hStr}
                    </button>
                  );
                })}
              </div>
              <div className="ui-tp-col" role="listbox" aria-label="Phút">
                {minutes.map((mStr) => {
                  const isSelected = parsed && Number(mStr) === parsed.minute;
                  return (
                    <button
                      key={mStr}
                      ref={isSelected ? activeMinuteRef : null}
                      type="button"
                      role="option"
                      aria-selected={Boolean(isSelected)}
                      className={`ui-tp-cell${isSelected ? ' is-selected' : ''}`}
                      onClick={() => selectMinute(mStr)}
                    >
                      {mStr}
                    </button>
                  );
                })}
              </div>
            </div>
            <div className="ui-dtp-footer">
              <button
                type="button"
                className="ui-dtp-link-btn"
                onClick={handleNow}
              >
                Hiện tại
              </button>
              <div className="ui-dtp-footer-right">
                {allowClear && displayValue && (
                  <button
                    type="button"
                    className="ui-dtp-link-btn is-muted"
                    onClick={handleClear}
                  >
                    Xóa
                  </button>
                )}
                <button
                  type="button"
                  className="ui-tp-ok-btn"
                  onClick={() => {
                    closeMenu();
                    triggerRef.current?.focus();
                  }}
                >
                  Xong
                </button>
              </div>
            </div>
          </div>,
          document.body,
        )}
    </>
  );
}
