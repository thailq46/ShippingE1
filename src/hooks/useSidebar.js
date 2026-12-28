import {useCallback, useEffect, useState} from 'react';
import {STORAGE_KEYS} from '../constants/storageKeys';

export function useSidebar() {
  const [isCollapsed, setIsCollapsed] = useState(() => {
    try {
      return (
        window.localStorage.getItem(STORAGE_KEYS.SIDEBAR_COLLAPSED) === '1'
      );
    } catch {
      return false;
    }
  });
  const [isMobileOpen, setIsMobileOpen] = useState(false);

  useEffect(() => {
    document.body.classList.toggle('sidebar-collapsed', isCollapsed);
    try {
      window.localStorage.setItem(
        STORAGE_KEYS.SIDEBAR_COLLAPSED,
        isCollapsed ? '1' : '0',
      );
    } catch {
      // ignore storage errors
    }
  }, [isCollapsed]);

  const toggleCollapse = useCallback(() => setIsCollapsed((prev) => !prev), []);
  const openMobile = useCallback(() => setIsMobileOpen(true), []);
  const closeMobile = useCallback(() => setIsMobileOpen(false), []);

  return {
    isCollapsed,
    isMobileOpen,
    toggleCollapse,
    openMobile,
    closeMobile,
  };
}
