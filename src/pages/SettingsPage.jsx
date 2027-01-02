import {
  CheckCircle2,
  Cloud,
  Columns3,
  Download,
  Eye,
  EyeOff,
  RefreshCw,
  RotateCcw,
  Save,
  ShieldCheck,
  Upload,
} from 'lucide-react';
import {useEffect, useRef, useState} from 'react';
import {DEFAULT_SHIPMENT_COLUMN_CONFIG} from '../constants/storageKeys';
import {useConfirm} from '../components/common/ConfirmDialog';
import {NotFoundView} from '../components/common/NotFoundView';

export function SettingsPage({
  auth,
  store,
  templateManager,
  orderPackingStore,
  onOpenLogin,
  onBackDashboard,
  showToast,
}) {
  const confirm = useConfirm();
  const isSuperAdmin = Boolean(auth?.isSuperAdmin);
  const jsonInputRef = useRef(null);

  const [shipForm, setShipForm] = useState(() => ({
    ...DEFAULT_SHIPMENT_COLUMN_CONFIG,
    ...store.columnConfig,
  }));
  const [opForm, setOpForm] = useState(() => ({
    webAppUrl: orderPackingStore.syncConfig?.webAppUrl || '',
    apiKey: orderPackingStore.syncConfig?.apiKey || '',
    a1SheetName: orderPackingStore.syncConfig?.a1SheetName || 'A1',
    planSheetName: orderPackingStore.syncConfig?.planSheetName || 'Plan ship',
  }));
  const [showTplKey, setShowTplKey] = useState(false);
  const [showOpKey, setShowOpKey] = useState(false);
  const [importMode, setImportMode] = useState('merge');
  const [savingGlobal, setSavingGlobal] = useState(false);
  const [remoteUpdatedAt, setRemoteUpdatedAt] = useState('');

  useEffect(() => {
    setShipForm({
      ...DEFAULT_SHIPMENT_COLUMN_CONFIG,
      ...store.columnConfig,
    });
  }, [store.columnConfig]);

  useEffect(() => {
    setOpForm({
      webAppUrl: orderPackingStore.syncConfig?.webAppUrl || '',
      apiKey: orderPackingStore.syncConfig?.apiKey || '',
      a1SheetName: orderPackingStore.syncConfig?.a1SheetName || 'A1',
      planSheetName: orderPackingStore.syncConfig?.planSheetName || 'Plan ship',
    });
  }, [orderPackingStore.syncConfig]);

  useEffect(() => {
    if (!isSuperAdmin || !auth?.isAuthConfigured) return;
    let active = true;
    auth
      .fetchAppConfig()
      .then((res) => {
        if (!active || !res) return;
        if (res.updatedAt) setRemoteUpdatedAt(res.updatedAt);
        if (res.shipmentColumnConfig) {
          setShipForm((prev) => ({...prev, ...res.shipmentColumnConfig}));
        }
        if (res.orderPacking) {
          setOpForm((prev) => ({
            ...prev,
            a1SheetName: res.orderPacking.a1SheetName || prev.a1SheetName,
            planSheetName: res.orderPacking.planSheetName || prev.planSheetName,
          }));
        }
      })
      .catch(() => {
        // Offline / old Code.gs fallback safely ignored
      });
    return () => {
      active = false;
    };
  }, [isSuperAdmin, auth?.isAuthConfigured]); // eslint-disable-line react-hooks/exhaustive-deps

  // Stealth 404 gate — never leak /settings existence, Super Admin role, URLs, or API Keys!
  if (!isSuperAdmin) {
    return <NotFoundView onBackHome={onBackDashboard} />;
  }

  const handleSaveGlobalShipmentConfig = async () => {
    setSavingGlobal(true);
    try {
      const okLocal = await store.saveShipmentColumnConfig(shipForm);
      if (!okLocal) return;

      if (auth.isAuthConfigured) {
        try {
          const saved = await auth.saveAppConfig({
            shipmentColumnConfig: shipForm,
          });
          setRemoteUpdatedAt(saved?.updatedAt || new Date().toISOString());
          showToast?.(
            'Đã lưu & đồng bộ cấu hình cột Shipment lên _AppConfig (không cần build lại).',
          );
        } catch (err) {
          showToast?.(
            `Đã lưu cục bộ; chưa đồng bộ được _AppConfig: ${err instanceof Error ? err.message : 'Lỗi mạng'}`,
          );
        }
      }
    } finally {
      setSavingGlobal(false);
    }
  };

  const handleSaveOrderPackingConfig = async () => {
    orderPackingStore.saveSyncConfig(opForm);
    if (auth.isAuthConfigured) {
      try {
        const saved = await auth.saveAppConfig({
          orderPacking: {
            a1SheetName: opForm.a1SheetName,
            planSheetName: opForm.planSheetName,
          },
        });
        setRemoteUpdatedAt(saved?.updatedAt || new Date().toISOString());
        showToast?.(
          'Đã lưu cấu hình Order Packing cục bộ & đồng bộ tên sheet lên _AppConfig.',
        );
      } catch {
        showToast?.('Đã lưu cấu hình Order Packing cục bộ.');
      }
    } else {
      showToast?.('Đã lưu cấu hình Order Packing.');
    }
  };

  const handleImportJson = async (file) => {
    if (!file) return;
    if (importMode === 'replace') {
      const ok = await confirm({
        title: 'Thay thế toàn bộ mẫu biên bản?',
        message:
          'Thay thế toàn bộ mẫu biên bản hiện tại bằng dữ liệu từ file JSON?',
        variant: 'warning',
        confirmText: 'Thay thế',
        cancelText: 'Hủy',
      });
      if (!ok) return;
    }
    try {
      await templateManager.importBackup(file, importMode);
    } catch (error) {
      showToast?.(
        error instanceof Error ? error.message : 'Không nhập được file JSON.',
      );
    }
  };

  return (
    <section className="st-page" aria-label="Cài đặt hệ thống Super Admin">
      <div className="st-hero">
        <div className="st-hero-title">
          <div className="st-hero-badge">
            <ShieldCheck size={15} />
            Super Admin · {auth.user?.displayName || auth.user?.username}
          </div>
          <h2>Cài đặt hệ thống tập trung</h2>
          <p>
            Mọi cấu hình kỹ thuật (cột Shipment, kết nối Google Sheets, tên
            sheet và sao lưu) được quản lý tại một nơi duy nhất. Thay đổi lưu
            lên <code>_AppConfig</code> áp dụng cho toàn bộ máy mà{' '}
            <strong>không cần build lại web</strong>.
          </p>
        </div>
        {remoteUpdatedAt && (
          <div className="st-meta-pill">
            <CheckCircle2 size={14} />
            <span>
              Đồng bộ _AppConfig:{' '}
              {new Date(remoteUpdatedAt).toLocaleString('vi-VN')}
            </span>
          </div>
        )}
      </div>

      {/* Section 1: Dynamic Shipment Column Config (_AppConfig) */}
      <div className="st-card">
        <div className="st-card-head">
          <div>
            <h3>
              <Columns3 size={17} />
              Cấu hình tên cột Shipment (toàn hệ thống)
            </h3>
            <p>
              Hỗ trợ nhiều tên cách nhau bằng dấu phẩy (ưu tiên tên đứng trước).
              Lưu đồng thời vào <code>_AppConfig</code> và{' '}
              <code>localStorage</code>.
            </p>
          </div>
          <div className="st-card-actions">
            <button
              type="button"
              className="btn btn-sm"
              onClick={() => setShipForm({...DEFAULT_SHIPMENT_COLUMN_CONFIG})}
            >
              <RotateCcw size={14} />
              Mặc định
            </button>
            <button
              type="button"
              className="btn btn-sm btn-primary"
              disabled={savingGlobal || store.isImportingShipment}
              onClick={handleSaveGlobalShipmentConfig}
            >
              <Save size={14} />
              {savingGlobal ? 'Đang lưu...' : 'Lưu & đồng bộ _AppConfig'}
            </button>
          </div>
        </div>

        <div className="st-grid-2">
          <div className="st-field">
            <label htmlFor="stShipDate">Cột ngày Shipment</label>
            <input
              id="stShipDate"
              type="text"
              value={shipForm.date}
              onChange={(e) =>
                setShipForm((prev) => ({...prev, date: e.target.value}))
              }
            />
          </div>
          <div className="st-field">
            <label htmlFor="stShipDn">Cột DN</label>
            <input
              id="stShipDn"
              type="text"
              value={shipForm.dn}
              onChange={(e) =>
                setShipForm((prev) => ({...prev, dn: e.target.value}))
              }
            />
          </div>
          <div className="st-field">
            <label htmlFor="stShipGpn">Cột GPN (PN)</label>
            <input
              id="stShipGpn"
              type="text"
              value={shipForm.gpn}
              onChange={(e) =>
                setShipForm((prev) => ({...prev, gpn: e.target.value}))
              }
            />
          </div>
          <div className="st-field">
            <label htmlFor="stShipQty">Cột SHIPPING QTY</label>
            <input
              id="stShipQty"
              type="text"
              value={shipForm.quantity}
              onChange={(e) =>
                setShipForm((prev) => ({...prev, quantity: e.target.value}))
              }
            />
          </div>
        </div>
      </div>

      {/* Section 2: Templates & Auth (Code.gs) */}
      <div className="st-card">
        <div className="st-card-head">
          <div>
            <h3>
              <Cloud size={17} />
              Kết nối Google Sheets — Templates &amp; Auth (Code.gs)
            </h3>
            <p>
              Đầu mối DB trung tâm lưu Mẫu biên bản, Tài khoản Users và{' '}
              <code>_AppConfig</code>.
            </p>
          </div>
          <div className="st-card-actions">
            <button
              type="button"
              className="btn btn-sm"
              disabled={Boolean(templateManager.syncBusy)}
              onClick={templateManager.testConnection}
            >
              <CheckCircle2 size={14} />
              Kiểm tra kết nối
            </button>
            <button
              type="button"
              className="btn btn-sm btn-primary"
              disabled={Boolean(templateManager.syncBusy)}
              onClick={templateManager.syncNow}
            >
              <RefreshCw
                size={14}
                className={templateManager.syncBusy ? 'tm-spin' : ''}
              />
              Đồng bộ mẫu ngay
            </button>
          </div>
        </div>

        <div className="st-grid-2">
          <div className="st-field span-2">
            <label htmlFor="stTplUrl">Web App URL (Code.gs)</label>
            <input
              id="stTplUrl"
              type="url"
              placeholder="https://script.google.com/macros/s/.../exec"
              value={templateManager.syncConfig.webAppUrl}
              onChange={(e) =>
                templateManager.updateSyncConfig({webAppUrl: e.target.value})
              }
            />
          </div>
          <div className="st-field span-2">
            <label htmlFor="stTplKey">API Key (Code.gs — tùy chọn)</label>
            <div className="tm-password-wrap">
              <input
                id="stTplKey"
                type={showTplKey ? 'text' : 'password'}
                value={templateManager.syncConfig.apiKey}
                onChange={(e) =>
                  templateManager.updateSyncConfig({apiKey: e.target.value})
                }
              />
              <button
                type="button"
                className="tm-eye-btn"
                aria-label={showTplKey ? 'Ẩn API Key' : 'Hiện API Key'}
                onClick={() => setShowTplKey((v) => !v)}
              >
                {showTplKey ? <EyeOff size={15} /> : <Eye size={15} />}
              </button>
            </div>
          </div>
        </div>

        <div className="st-backup-row">
          <div>
            <strong>Sao lưu ngoại tuyến mẫu biên bản (.json)</strong>
            <span>
              Đang có {templateManager.families.length} hãng và{' '}
              {templateManager.versions.length} phiên bản.
            </span>
          </div>
          <div className="st-card-actions">
            <label className="st-radio-inline">
              <input
                type="radio"
                name="stImportMode"
                value="merge"
                checked={importMode === 'merge'}
                onChange={() => setImportMode('merge')}
              />
              Hợp nhất
            </label>
            <label className="st-radio-inline">
              <input
                type="radio"
                name="stImportMode"
                value="replace"
                checked={importMode === 'replace'}
                onChange={() => setImportMode('replace')}
              />
              Thay thế
            </label>
            <button
              type="button"
              className="btn btn-sm"
              onClick={templateManager.exportBackup}
            >
              <Download size={14} />
              Xuất JSON
            </button>
            <input
              ref={jsonInputRef}
              type="file"
              accept=".json,application/json"
              hidden
              onChange={(e) => {
                handleImportJson(e.target.files?.[0]);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              className="btn btn-sm btn-soft"
              onClick={() => jsonInputRef.current?.click()}
            >
              <Upload size={14} />
              Nhập JSON
            </button>
          </div>
        </div>
      </div>

      {/* Section 3: Order Packing (OrderPacking.gs) */}
      <div className="st-card">
        <div className="st-card-head">
          <div>
            <h3>
              <Cloud size={17} />
              Kết nối Google Sheets — Order Packing (OrderPacking.gs)
            </h3>
            <p>
              Cấu hình kết nối Live DB và tên sheet mặc định cho A1 &amp; Plan
              ship.
            </p>
          </div>
          <div className="st-card-actions">
            {orderPackingStore.isLiveDb && (
              <button
                type="button"
                className="btn btn-sm"
                onClick={async () => {
                  const ok = await confirm({
                    title: 'Ngắt kết nối Google Sheets Live DB?',
                    message:
                      'Chuyển Order Packing về chế độ Offline Excel. Bạn có thể kết nối lại bất cứ lúc nào.',
                    variant: 'warning',
                    confirmText: 'Ngắt kết nối',
                    cancelText: 'Hủy',
                  });
                  if (ok) orderPackingStore.disconnectDb();
                }}
              >
                Ngắt kết nối DB
              </button>
            )}
            <button
              type="button"
              className="btn btn-sm btn-primary"
              onClick={handleSaveOrderPackingConfig}
            >
              <Save size={14} />
              Lưu cấu hình Order Packing
            </button>
          </div>
        </div>

        <div className="st-grid-2">
          <div className="st-field span-2">
            <label htmlFor="stOpUrl">Web App URL (OrderPacking.gs)</label>
            <input
              id="stOpUrl"
              type="url"
              placeholder="https://script.google.com/macros/s/.../exec"
              value={opForm.webAppUrl}
              onChange={(e) =>
                setOpForm((prev) => ({...prev, webAppUrl: e.target.value}))
              }
            />
          </div>
          <div className="st-field span-2">
            <label htmlFor="stOpKey">API Key (OrderPacking.gs — tùy chọn)</label>
            <div className="tm-password-wrap">
              <input
                id="stOpKey"
                type={showOpKey ? 'text' : 'password'}
                value={opForm.apiKey}
                onChange={(e) =>
                  setOpForm((prev) => ({...prev, apiKey: e.target.value}))
                }
              />
              <button
                type="button"
                className="tm-eye-btn"
                aria-label={showOpKey ? 'Ẩn API Key' : 'Hiện API Key'}
                onClick={() => setShowOpKey((v) => !v)}
              >
                {showOpKey ? <EyeOff size={15} /> : <Eye size={15} />}
              </button>
            </div>
          </div>
          <div className="st-field">
            <label htmlFor="stOpA1">Tên sheet Master A1</label>
            <input
              id="stOpA1"
              type="text"
              value={opForm.a1SheetName}
              onChange={(e) =>
                setOpForm((prev) => ({...prev, a1SheetName: e.target.value}))
              }
            />
          </div>
          <div className="st-field">
            <label htmlFor="stOpPlan">Tên sheet Plan ship</label>
            <input
              id="stOpPlan"
              type="text"
              value={opForm.planSheetName}
              onChange={(e) =>
                setOpForm((prev) => ({...prev, planSheetName: e.target.value}))
              }
            />
          </div>
        </div>
      </div>

      {/* Section 4: Role summary */}
      <div className="st-card st-role-guide">
        <h3>Phân cấp quyền hệ thống</h3>
        <ul>
          <li>
            <strong>Super Admin (<code>V1584553_SP</code>):</strong> Toàn quyền
            hệ thống — duy nhất quyền mở <code>/settings</code>, chỉnh{' '}
            <code>_AppConfig</code>, kết nối DB, sao lưu JSON và bảo vệ tài
            khoản Super Admin. <em>Khuyến nghị đổi mật khẩu ngay sau lần đăng nhập đầu tiên.</em>
          </li>
          <li>
            <strong>Admin (tài khoản cho mượn/hỗ trợ):</strong> Thêm/sửa/xóa dữ
            liệu Order Packing, Master A1, xóa mẫu/phiên bản biên bản —{' '}
            <strong>không thấy</strong> <code>/settings</code>, URL hay API Key.
          </li>
          <li>
            <strong>User / Khách:</strong> Sử dụng mẫu có sẵn, nhân bản/tạo mới
            mẫu biên bản và xem dữ liệu.
          </li>
        </ul>
      </div>
    </section>
  );
}
