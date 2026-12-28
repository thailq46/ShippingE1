# ĐẶC TẢ LOGIC & LUỒNG HOẠT ĐỘNG — PHA 2 (DeliveryV2)

Hãy đọc kỹ codebase hiện tại trong `DeliveryV2` (sử dụng React + Vite + JavaScript `.js`/`.jsx`, KHÔNG tạo file `.ts`/`.tsx`, KHÔNG thêm thư viện gọi CDN ngoài và KHÔNG cài thêm state manager mới). Giữ nguyên kiến trúc phân lớp `hooks/` + `services/` + `constants/` + `components/` đang có.

---

## 1. Bản đồ file cần tạo mới và nâng cấp

### Tạo mới
- `apps-script/Code.gs` — Backend Google Apps Script quản lý Google Sheets (2 tab) + Google Drive tùy chọn.
- `src/data/defaultTemplates.js` — Dữ liệu seed mặc định `v1` chuẩn hóa từ `src/constants/carriers.js` (thay thế hoàn toàn dữ liệu giả ở `src/data/mockTemplateManager.js`).
- `src/services/templateStorage.js` — Tầng lưu trữ cục bộ ưu tiên `IndexedDB`, tự fallback sang `localStorage`.
- `src/services/templateSync.js` — Tầng gọi API `GET`/`POST` đồng bộ với Google Apps Script Web App.
- `src/services/templateExcelParser.js` — Tầng đọc file Excel mẫu (`.xls`/`.xlsx`/`.xlsm`) trích xuất ra `draftSchema` + `warnings` (dùng lại đúng thư viện Excel đang có trong `truckInfoImporter.js` / `shipmentImporter.js`).
- `src/services/templateBackup.js` — Xuất / Nhập file sao lưu cấu hình `.json` (tự lược bỏ dữ liệu nhị phân `rawFile.buffer`).

### Nâng cấp / Nối dây vào code hiện có
- `src/constants/storageKeys.js` — Bổ sung các key lưu trữ cho Template DB, Fallback localStorage và SyncConfig (`webAppUrl`, `apiKey`, `lastSyncedAt`, `defaultAuthor`).
- `src/hooks/useTemplateManager.js` — Chuyển toàn bộ logic mock sang kiến trúc **Local-First Hybrid** (gọi các service mới), cung cấp state + action + selector cho toàn app.
- `src/hooks/useDeliveryStore.js` — Gắn `templateFamilyId` và `templateVersionId` vào từng chuyến khi import `TRUCK INFO`; thêm action đổi `templateVersionId` riêng cho chuyến đang chọn.
- `src/components/modals/TemplateModal.jsx` — Nối toàn bộ nút bấm/dropzone/tab từ Pha 1 vào action thật của `useTemplateManager.js`, hiển thị trạng thái lưu (`IndexedDB` / `localStorage`) và cảnh báo map cột từ Excel parser.
- `src/components/delivery/FilterBar.jsx` — Render các nút lọc hãng động từ danh sách `families` trong `useTemplateManager.js` (giữ `ALL` đứng đầu).
- `src/components/delivery/DeliveryNotePaper.jsx` & `src/pages/DeliveryPage.jsx` — Render bản xem trước từ `getSchemaForTrip(selectedTrip)` và nối dropdown chọn version trên thanh tiêu đề Preview vào action đổi version riêng của chuyến.
- `src/components/dashboard/*` (`CarrierProgressCard.jsx`, `CarrierRankingCard.jsx`, `StatsGrid.jsx`) — Đảm bảo tương thích an toàn nếu người dùng tạo thêm hãng mới chưa có trong danh sách tĩnh ban đầu của `carriers.js`.
- `src/services/excelExporter.js` — Đảm bảo xuất file tương thích 100% với cấu trúc bảng render từ `TemplateSchema` động (không phá vỡ luồng xuất `.xls`/`.xlsx` đang chạy tốt).

---

## 2. Kiến trúc & Quy tắc bất biến

1. **Local-First (Đọc tức thì từ RAM/Cache):**
   - Mọi thao tác hiển thị (Preview, Filter, Import chuyến, Xuất Excel) chỉ đọc từ state trong `useTemplateManager.js`. App chạy bình thường ngay cả khi mất mạng hoặc công ty chặn kết nối.
2. **Immutable Versioning (Không ghi đè lịch sử):**
   - Mỗi lần sửa tay trên Editor hoặc upload file Excel mới đều sinh phiên bản `v(N+1)`.
   - Rollback chỉ đổi con trỏ `family.activeVersionId` về phiên bản cũ, không xóa các bản mới hơn.
3. **Bảo mật dữ liệu nghiệp vụ:**
   - Chỉ lưu/đồng bộ **Template Schema** (cấu trúc cột, nhãn cố định, cấu hình hiển thị) và tùy chọn file Excel mẫu trống lên Google Sheets/Drive.
   - Tuyệt đối **không** gửi dữ liệu chuyến (`TRUCK INFO`, `Shipment`, số hóa đơn, PN, số lượng, chữ ký) ra khỏi trình duyệt.

---

## 3. Cấu trúc dữ liệu chuẩn (JS Object Shape)

### `family` (lưu trong store `template_families`)
```js
{
  familyId: 'nippon',                 // slug duy nhất
  name: 'Nippon Express',
  matchKeywords: ['nippon', 'nippon express'],
  activeVersionId: 'nippon_v2',
  latestVersion: 2,
  updatedAt: '2026-12-29T00:00:00.000Z',
  syncStatus: 'synced'                // 'synced' | 'pending' | 'local'
}

// version (lưu trong store template_versions)
{
  versionId: 'nippon_v2',
  familyId: 'nippon',
  version: 2,
  sourceType: 'uploaded_xlsx',        // 'default' | 'uploaded_xlsx' | 'manual_edit'
  changeNote: 'Thêm cột BOX theo mẫu mới',
  createdBy: 'Admin',
  createdAt: '2026-12-29T00:00:00.000Z',
  schema: {
    displayForwarder: 'Nippon Express',
    templateFile: 'Nippon Express',
    signatureCarrier: 'Nippon Express',
    delivererName: 'Fushan Technology ( Viet Nam) LLC',
    delivererAddress: 'Road 6 No.8, VSIP Bac Ninh Industrial...',
    headerAlignment: 'center',
    columns: [
      { key: 'no', label: 'No.', width: 5 },
      { key: 'dnn', label: 'DNN', width: 11 }
    ],
    quantityCells: [
      { type: 'label', span: 3 },
      { type: 'unit', span: 1 },
      { type: 'weight', span: 6 }
    ],
    unitLabel: 'Pallet',
    metricKey: 'plts',
    metricLabel: 'Pallet',
    remarkPosition: 'after-grid',
    remarkText: 'Ghi chú/ Remark: Hàng nguyên đai, nguyên kiện...',
    damageNote: 'Kiện hàng không bị móp méo...',
    warehouseLabel: 'Warehouse',
    signatureRoles: ['Warehouse', 'Security', 'Driver (Lái xe)', 'ĐẠI DIỆN BÊN NHẬN (RECEIPT PARTY)'],
    showAttachmentConfirmation: true,
    attachmentLabelSpan: 4,
    attachmentOptionSpan: 2
  },
  rawFileUrl: '',
  rawFile: null,                      // { fileName, mimeType, buffer: ArrayBuffer } — chỉ lưu ở IndexedDB
  syncStatus: 'synced'                // 'synced' | 'pending' | 'local'
}

/*
4. Logic 5 luồng hoạt động chính
Luồng 1: Khởi tạo & Đồng bộ nền (useTemplateManager.js + templateStorage.js)
Khi app mount, gọi templateStorage.initAndLoad():

Mở IndexedDB (DeliveryNoteTemplatesDB, 2 object store: template_families, template_versions).

Nếu trình duyệt chặn hoặc lỗi IndexedDB (VD mở qua file:// bị SecurityError) → tự chuyển sang adapter localStorage (tự lọc bỏ rawFile.buffer) và trả về storageMode: 'localStorage'.

Nếu DB rỗng → nạp 6 mẫu mặc định v1 từ src/data/defaultTemplates.js, lưu xuống DB cục bộ và đưa lên React state để UI render ngay lập tức.

Chạy ngầm (nếu đã lưu webAppUrl trong SyncConfig):

Gọi GET ?action=getMeta.

Nếu Remote có hãng mới hoặc latestVersion / activeVersionId / updatedAt mới hơn Local → gọi GET ?action=listAll → hợp nhất vào DB cục bộ (bảo toàn các bản syncStatus === 'pending' ở máy, không xóa đè) → cập nhật state và gọi useToast báo "Đã đồng bộ mẫu biên bản mới".

Luồng 2: Tạo mới / Sửa mẫu thủ công (Option A)
Mọi chỉnh sửa trên TemplateModal.jsx chỉ thay đổi draftSchema cục bộ trong modal.

Nút Áp dụng xem thử: truyền tạm draftSchema sang DeliveryNotePaper.jsx để kiểm tra trực quan mà chưa lưu DB.

Nút Lưu thành v(N+1):

Validate: tên hãng không rỗng, có ít nhất 1 cột, bắt buộc có changeNote, cảnh báo nếu tổng % độ rộng cột khác 100%.

Optimistic Save: tính nextVersion = latestVersion + 1, lưu ngay vào templateStorage với syncStatus = hasWebAppUrl ? 'pending' : 'local', cập nhật activeVersionId và re-render toàn app ngay lập tức.

Sync Remote (nếu có webAppUrl): gửi POST (action: 'createVersion') kèm schema (và rawFileBase64 nếu có). Thành công → cập nhật lại số version chuẩn server trả về + rawFileUrl + syncStatus: 'synced'. Thất bại → giữ nguyên bản local ở trạng thái pending và thông báo toast để đồng bộ bù sau.

Luồng 3: Upload file Excel mẫu → Trích xuất Schema (Option B → A)
Người dùng thả/chọn file .xls/.xlsx/.xlsm vào Dropzone trong TemplateModal.jsx.

Đọc file.arrayBuffer() và gọi templateExcelParser.parseTemplateWorkbook(buffer, file.name):

Đọc sheet đầu tiên, xử lý chính xác ô gộp (!merges) và giữ xuống dòng \n.

Dò dòng tiêu đề bảng hàng hóa (quét dòng 1 → 30): chấm điểm các dòng dựa theo từ điển cột (no., dnn, plts, box, loose, gps, invoice, ticket, pn, mã hàng, qty, cds, tracking, truck). Chọn dòng điểm cao nhất.

Trích columns & widths: map từng ô header sang key tương ứng; ô không khớp từ điển thì gán key: 'custom' và đẩy vào mảng warnings. Quy đổi độ rộng cột Excel (!cols) sang % chuẩn hóa tổng đúng 100%.

Trích thông tin bao quanh: tên hãng ở phần tiêu đề, bên giao (Công ty giao hàng, Địa chỉ), dòng tổng số lượng (Pallet/CTNs, có cột KG hay không → dựng quantityCells), dòng Remark, dòng damageNote (lưu ý móp méo/sứt mẻ nếu có), cột đầu chữ ký (Warehouse/Logistics), kiểm tra tồn tại khối xác nhận chứng từ kèm theo (Yes (Có) / No (Không) → showAttachmentConfirmation).

Không tự lưu DB: đổ draftSchema lên form Editor, hiển thị danh sách warnings (nếu có cột cần map tay) và giữ tạm rawFile ({ fileName, mimeType, buffer }) trong state draft. Người dùng kiểm tra rồi bấm Lưu thành v(N+1) → đi theo Luồng 2 với sourceType: 'uploaded_xlsx'.

Luồng 4: Rollback & Chọn phiên bản riêng từng chuyến
Rollback toàn cục (Tab Lịch sử trong TemplateModal.jsx):

Bấm Dùng lại bản này → đổi family.activeVersionId = targetVersionId, lưu vào templateStorage, cập nhật state và gửi POST (action: 'setActiveVersion') nếu có webAppUrl.

Gắn cứng phiên bản khi import TRUCK INFO (useDeliveryStore.js):

Khi tạo từng chuyến trong danh sách trips, gọi matchFamilyByForwarder(trip.forwarder) (so khớp matchKeywords không phân biệt hoa/thường) để gán trip.templateFamilyId và trip.templateVersionId = family.activeVersionId.

Dropdown chọn phiên bản trên Preview (DeliveryPage.jsx):

Liệt kê toàn bộ versions của trip.templateFamilyId.

Khi đổi lựa chọn → chỉ cập nhật trip.templateVersionId của đúng chuyến đang xem; DeliveryNotePaper.jsx re-render theo schema của version đó mà không ảnh hưởng các chuyến khác.

Luồng 5: Đồng bộ Google Sheets & Sao lưu .json (Tab 3)
Kiểm tra kết nối: gọi GET ?action=ping → báo trạng thái kết nối, tên Sheet, giờ server hoặc lỗi cụ thể (sai URL / sai API Key / firewall chặn redirect).

Đồng bộ ngay:

Nếu Remote rỗng → gọi POST seedDefaults đẩy bộ mẫu local lên.

Đẩy lần lượt các bản syncStatus === 'pending' từ Local lên Remote.

Gọi GET ?action=listAll kéo về hợp nhất và cập nhật lastSyncedAt.

Backup .json (templateBackup.js):

Export: tạo file bbgh-templates-backup-YYYYMMDD.json chứa { exportedAt, families, versions }, bắt buộc xóa rawFile.buffer trước khi stringify.

Import: validate dữ liệu JSON → cho phép hợp nhất (thêm version chưa có) hoặc thay thế sau khi xác nhận → lưu DB và cập nhật state.

5. Đặc tả Backend Google Apps Script (apps-script/Code.gs)
Tự động tạo 2 tab kèm header nếu chưa có:

Template_Families: family_id, name, match_keywords, active_version_id, latest_version, updated_at

Template_Versions: version_id, family_id, version, source_type, change_note, schema_json, raw_file_url, created_by, created_at

Tránh lỗi CORS Preflight: templateSync.js bắt buộc gửi POST với headers: { 'Content-Type': 'text/plain;charset=utf-8' } và body JSON.stringify(payload). Code.gs đọc qua JSON.parse(e.postData.contents).

Chống xung đột ghi đồng thời: bọc toàn bộ thao tác ghi trong LockService.getScriptLock().waitLock(10000) với try ... finally { lock.releaseLock(); }.

Server tự tính version: khi createVersion, server đọc latest_version thực tế trên Sheet rồi cộng 1 để tránh 2 người lưu đè số phiên bản.

Script Properties tùy chọn:

API_KEY: nếu có thiết lập, kiểm tra khớp apiKey ở mọi request GET/POST, sai trả { ok: false, error: 'UNAUTHORIZED' }.

DRIVE_FOLDER_ID: nếu có và payload kèm rawFileBase64 + rawFileName, lưu file Excel gốc lên Drive và ghi URL vào raw_file_url.

Endpoints:

GET: ping, getMeta, listAll

POST: createVersion, setActiveVersion, seedDefaults

Tất cả trả JSON chuẩn { ok: true/false, data, error } bằng ContentService.createTextOutput(...).setMimeType(ContentService.MimeType.JSON).

Đính kèm hướng dẫn deploy từng bước trong comment ở đầu file apps-script/Code.gs.
*/