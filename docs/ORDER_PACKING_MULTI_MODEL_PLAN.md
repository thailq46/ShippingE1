# Kế hoạch mở rộng Order Packing — Đa Dự án & Đa Model (`P26`, `P27`...)

Tài liệu này mô tả kiến trúc mở rộng chức năng **Order Packing & Chia Pallet** từ 1 file duy nhất (`P26 · CGY4`) sang **nhiều Dự án (`P26`, `P27`, `P28`...) × nhiều Model (`CGY4`, `4CS4`, `PKK4`...)** với nguyên tắc:

> **Chỉ cài đặt Apps Script 1 lần duy nhất. Người KHÔNG biết code vẫn tự thêm/đổi/lưu trữ Model trong ~30 giây ngay trên giao diện web.**

---

## 1. Mục tiêu & Nguyên tắc thiết kế

- **Mỗi Model = 1 file Google Sheets độc lập** (`CGY4`, `4CS4`, `PKK4`, `P27...`) giữ riêng:
  - `A1` (Master quy cách đóng gói)
  - `Plan ship`
  - `Check sheet PK`
  - `_AppConfig` (mapping cột riêng cho từng file, đề phòng mỗi model đổi tên cột khác nhau)
- **Không sửa `.env`** khi thêm model hoặc lên dự án mới (`P27`, `P28`).
- **Không tạo Web App URL mới** cho từng file Google Sheets.
- **Tương thích ngược 100%** với `P26 · CGY4` đang chạy hiện tại.
- **Chống nhầm lẫn dữ liệu** giữa các model (không dùng chung cache, luôn hiển thị rõ nhãn `Dự án · Model` trên màn hình và tên file Excel xuất ra).

---

## 2. Kiến trúc tổng thể

Hiện tại `apps-script/OrderPacking.gs` **đã hỗ trợ sẵn** `SpreadsheetApp.openById(spreadsheetId)`. Ta chỉ cần thêm 1 tab danh bạ `_Models` trong file Google Sheets trung tâm:

```mermaid
flowchart LR
    U["Người dùng / OP trên Web"] --> W["Thanh chọn nhanh: Dự án · Model"]
    W -->|"P26 · CGY4"| API["1 Web App URL duy nhất (OrderPacking.gs)"]
    W -->|"P26 · 4CS4"| API
    W -->|"P26 · PKK4"| API
    W -->|"P27 · Model mới..."| API
    API --> REG["Sheet danh bạ: _Models"]
    API -->|"openById(id)"| S1["File GG Sheets: P26 · CGY4"]
    API -->|"openById(id)"| S2["File GG Sheets: P26 · 4CS4"]
    API -->|"openById(id)"| S3["File GG Sheets: P26 · PKK4"]
    API -->|"openById(id)"| S4["File GG Sheets: P27 · ..."]
```

### Lợi ích
- Thêm model mới hay cả 1 dự án `P27` mới **không cần chạm code**.
- Khi dự án `P26` kết thúc, chỉ cần chuyển `status = archived` để ẩn khỏi dropdown mặc định — dữ liệu cũ vẫn xem lại được bất cứ lúc nào.
- Tái sử dụng nguyên vẹn hệ thống **JWT Auth**, **Optimistic Locking (`ROW_CONFLICT`)**, **Web Worker đọc file DC**, **Chế độ Copy giữ màu**, **Notification** và **ConfirmDialog** đã có.

---

## 3. Quy trình cho người KHÔNG biết code (~30 giây)

```mermaid
flowchart TD
    A["1. Tạo / Copy file Google Sheets cho Model mới"] --> B["2. Share quyền Editor cho tài khoản Google chạy Web App"]
    B --> C["3. Trên Web bấm '+ Thêm Model' và dán link Google Sheets"]
    C --> D["App tự tách spreadsheetId từ đường link"]
    D --> E{"Kiểm tra kết nối & tên 3 tab"}
    E -->|"Chưa share quyền"| F["Báo: Hãy Share quyền Editor cho tài khoản hệ thống"]
    E -->|"Sai tên sheet"| G["Báo: Không tìm thấy tab + liệt kê tên sheet đang có"]
    E -->|"Trùng tên / link"| H["Báo: Model hoặc file đã tồn tại"]
    F --> B
    G --> C
    H --> C
    E -->|"Hợp lệ"| I["Lưu vào sheet danh bạ _Models"]
    I --> J["Hiện ngay trên Dropdown Dự án · Model để OP dùng"]
```

Chi tiết 3 bước:

1. **Tạo file Google Sheets của model mới**
   - Cách nhanh nhất: mở file `CGY4` → **File → Make a copy** → đổi tên thành `4CS4 Order Packing`.
   - Hoặc dùng sẵn file Google Sheets riêng của model đó.
2. **Cấp quyền truy cập**
   - Bấm **Share** → cấp quyền **Editor** cho tài khoản Google đang chạy Web App (`Execute as: Me`).
   - *(Nếu dùng chung 1 tài khoản Google của bạn thì bỏ qua bước này.)*
3. **Thêm trên giao diện Web** (chỉ cần tài khoản **Admin**):
   - Bấm **`Quản lý Dự án / Model`** → **`+ Thêm Model`**.
   - Chọn **Dự án** (`P26`) hoặc nhập mới (`P27`).
   - Nhập **Tên Model** (`4CS4`).
   - **Dán nguyên đường link Google Sheets** từ thanh địa chỉ trình duyệt (hệ thống tự tách `spreadsheetId` — người dùng không cần biết ID là gì).
   - Xác nhận tên 3 tab (`A1`, `Plan ship`, `Check sheet PK` — có thể sửa nếu file dùng tên khác).
   - Bấm **Kiểm tra & Lưu** → web tự kiểm tra kết nối, đủ sheet rồi thêm ngay vào dropdown chọn Model trên đầu trang.

---

## 4. Cấu trúc sheet danh bạ `_Models` (Google Sheets làm DB)

Lưu trong file Google Sheets trung tâm (mặc định của `OrderPacking.gs` — tự tạo tab `_Models` ở lần lưu đầu tiên, giống cách `_AppConfig` hoạt động):

| Cột | Ví dụ | Bắt buộc | Mô tả |
|---|---|---|---|
| `modelKey` | `P26_4CS4` | Có | Khóa duy nhất (`PROJECT_MODEL`, viết hoa, không dấu/khoảng trắng) |
| `project` | `P26` | Có | Tên dự án (`P26`, `P27`, `P28`...) |
| `modelName` | `4CS4` | Có | Tên model hiển thị trên dropdown |
| `spreadsheetId` | `1XsxoCnK...` | Có | ID tự tách từ URL Google Sheets |
| `a1SheetName` | `A1` | Có | Tên tab Master A1 |
| `planSheetName` | `Plan ship` | Có | Tên tab Plan ship |
| `pkSheetName` | `Check sheet PK` | Có | Tên tab Check sheet PK |
| `status` | `active` | Có | `active` (đang dùng) hoặc `archived` (lưu trữ/ẩn) |
| `color` | `#6366f1` | Không | Màu nhãn badge để OP phân biệt nhanh từng model |
| `updatedAt` | ISO string | Có | Thời điểm cập nhật gần nhất |

---

## 5. Thiết kế giao diện trên Web (dễ nhìn, chống dán nhầm)

### A. Thanh chọn nhanh ngay đầu trang `Order Packing`

```mermaid
sequenceDiagram
    actor OP as Người dùng / OP
    participant Web as Web DeliveryHub
    participant API as Apps Script (OrderPacking.gs)
    participant Reg as Tab _Models
    participant Sheet as File GG Sheets (P26 · 4CS4)

    OP->>Web: Mở trang Order Packing
    Web->>API: GET listModels
    API->>Reg: Đọc danh sách Model đang active
    Reg-->>API: CGY4, 4CS4, PKK4...
    API-->>Web: Trả danh sách cho Dropdown

    OP->>Web: Chuyển sang "P26 · 4CS4"
    Web->>Web: Xóa filter, thoát Chế độ Copy, đóng modal cũ
    Web->>API: GET load (spreadsheetId của 4CS4)
    API->>Sheet: Đọc A1 + Plan ship + _AppConfig của 4CS4
    Sheet-->>API: Dữ liệu riêng của 4CS4
    API-->>Web: Trả dữ liệu + mapping cột riêng
    Web-->>OP: Hiển thị badge "P26 · 4CS4" & chia pallet chuẩn
```

- Dropdown 1: **Dự án** (`P26`, `P27`...)
- Dropdown 2: **Model** (`CGY4`, `4CS4`, `PKK4`...)
- Nhớ lựa chọn gần nhất của từng người trên trình duyệt (`localStorage`).
- Khi chuyển model:
  - Tự reset bộ lọc, phân trang, `pkCopyMode` / danh sách tick chọn copy, và modal đang mở.
  - Tải dữ liệu trực tiếp của file mới (`A1`, `Plan ship`, `Check sheet PK`, `_AppConfig`).
  - Hiển thị nhãn màu rõ ràng (ví dụ: **`P26 · 4CS4`**) ngay cạnh tiêu đề và trên tên file Excel xuất ra (`OrderPacking_P26_4CS4_20270105.xlsx`).

### B. Modal **`Quản lý Dự án / Model`** (Admin)
- Danh sách toàn bộ model đang có (lọc theo dự án / hiện cả `archived`).
- **+ Thêm Model**: dán URL Google Sheets → nút **Kiểm tra kết nối** (báo danh sách sheet tìm thấy) → **Lưu**.
- **Sửa thông tin**: đổi tên hiển thị, màu nhãn, tên sheet, hoặc link file.
- **Copy cấu hình mapping**: sao chép nhanh `_AppConfig` (mapping cột DC ↔ Plan ship ↔ PK) từ model mẫu (vd `CGY4`) sang model mới (`4CS4`) trong 1 click.
- **Lưu trữ / Khôi phục (`Archive` / `Restore`)**: ẩn dự án cũ khi sang `P27` mà không mất dữ liệu.

### C. Thông báo lỗi thân thiện cho người không rành kỹ thuật
| Tình huống | Thông báo hiển thị |
|---|---|
| Dán link không đúng định dạng | `Đường link Google Sheets chưa hợp lệ. Hãy copy nguyên link từ thanh địa chỉ (https://docs.google.com/spreadsheets/d/...).` |
| Quên Share quyền Editor | `Chưa mở được file. Hãy Share quyền "Editor" file Google Sheets này cho tài khoản Google của hệ thống rồi thử lại.` |
| Sai tên tab (`Plan ship` / `A1`) | `Không tìm thấy sheet "Plan ship". Các sheet đang có trong file là: [ ... ].` |
| Trùng `modelKey` hoặc trùng link file | `Model "P26 · 4CS4" (hoặc link Google Sheets này) đã tồn tại trong danh bạ.` |

---

## 6. Thay đổi kỹ thuật dự kiến

### Backend (`apps-script/OrderPacking.gs`)
- Helper `getSpreadsheetForRequest(bodyOrParams)`:
  - Nếu có truyền `spreadsheetId` → gọi `SpreadsheetApp.openById(spreadsheetId)`.
  - Nếu không truyền → dùng mặc định cũ (`SPREADSHEET_ID` trong Script Properties hoặc `getActiveSpreadsheet()`) → **không phá vỡ `CGY4`**.
- Các action mới:
  - `GET ?action=listModels` — trả danh sách model từ tab `_Models` (công khai cho mọi user/OP chọn model; nếu tab `_Models` trống/chưa tạo thì trả mặc định 1 mục `P26 · CGY4`).
  - `GET ?action=inspectSpreadsheet&spreadsheetId=...` — kiểm tra quyền truy cập và trả về tên file + danh sách tên tab có sẵn để hỗ trợ tự điền cho người không biết code.
  - `POST { action: 'upsertModel', authToken, ... }` *(bắt buộc **Admin**)* — thêm/sửa model trong `_Models`.
  - `POST { action: 'archiveModel', authToken, modelKey, status }` *(bắt buộc **Admin**)* — ẩn/khôi phục model.

### Frontend
- Helper thuần `src/utils/modelRegistryHelpers.js`:
  - `extractSpreadsheetId(urlOrId)`: tách ID chuẩn từ đủ loại link Google Sheets (`/d/.../edit`, `/d/.../view`, có `?gid=...`, có khoảng trắng/NBSP, hoặc nhập thẳng ID).
  - `buildModelKey(project, modelName)` & `validateModelInput(form, existingModels)`.
  - `groupModelsByProject(models, { includeArchived })`.
- `src/services/orderPackingSync.js`: truyền `spreadsheetId` vào mọi GET/POST và thêm `fetchOrderPackingModels`, `inspectOrderPackingSpreadsheet`, `upsertOrderPackingModel`, `setOrderPackingModelStatus`.
- `src/hooks/useOrderPackingStore.js`: quản lý `models`, `activeModelKey`, `activeModel`, `switchModel(modelKey)` (reset sạch state cũ khi đổi model để không bao giờ trộn dữ liệu giữa `CGY4` và `4CS4`).
- `src/components/order-packing/ModelManagerModal.jsx`: giao diện quản lý Dự án / Model cho Admin.
- `src/pages/OrderPackingPage.jsx`: thanh chọn nhanh **Dự án · Model** + badge màu phân biệt + nút **Quản lý Model** (chỉ hiện với Admin).

### Luồng dữ liệu Ghi / Sửa / Chống xung đột & Phân quyền

```mermaid
flowchart LR
    subgraph UserFlow["Mọi người dùng (kể cả chưa đăng nhập)"]
        DC["Tải file Shipment DC (.xlsm)"] --> WK["Web Worker đọc nền (nhanh, không đơ UI)"]
        WK --> MAP["Áp dụng mapping cột (_AppConfig riêng)"]
        MAP --> APP["Ghi nối vào Plan ship & Check sheet PK"]
    end

    subgraph AdminFlow["Chỉ tài khoản Admin (JWT 10 phút)"]
        EDIT["Sửa dòng Plan ship / CRUD Master A1 / Quản lý Model"] --> JWT["Kiểm tra JWT Admin"]
        JWT --> LOCK["LockService (khóa tránh ghi đè song song)"]
        LOCK --> CHK{"So sánh snapshot cũ với dữ liệu mới trên Sheet"}
        CHK -->|"Khớp"| SAVE["Ghi xuống Sheet & đồng bộ Check sheet PK"]
        CHK -->|"Đã bị người khác sửa"| CONF["Trả ROW_CONFLICT -> Hộp thoại Tải lại / Vẫn ghi đè"]
    end

    APP --> LOCK
```

### Bảo mật & Phân quyền
- **Mọi người (kể cả chưa đăng nhập):** được chọn Dự án/Model, xem dữ liệu, lọc, copy giữ màu, làm Order Packing từ file DC và tùy chỉnh mapping cột (`_AppConfig`).
- **Chỉ tài khoản Admin (`verifyAdminJwt`):** mới được **Thêm / Sửa / Archive Model** trong `_Models`, sửa/thêm tay `Plan ship`, CRUD `Master A1`.

---

## 7. Vòng đời Dự án / Model & Lộ trình triển khai

```mermaid
stateDiagram-v2
    [*] --> Active: Admin thêm Model (dán link GG Sheets)
    Active --> Active: Đọc/ghi A1, Plan ship, Check sheet PK, _AppConfig
    Active --> Archived: Kết thúc dự án (vd: P26 -> P27)
    Archived --> Active: Khôi phục khi cần tra cứu / chỉnh lại
```

### Giai đoạn 1 — Lõi đa Dự án / đa Model *(khuyên làm trước)*
- [ ] Thêm tab `_Models`, `listModels`, `inspectSpreadsheet`, `upsertModel`, `archiveModel` và hỗ trợ `spreadsheetId` theo từng request trong `apps-script/OrderPacking.gs`.
- [ ] Tạo `src/utils/modelRegistryHelpers.js` + mở rộng `orderPackingSync.js` và `useOrderPackingStore.js`.
- [ ] Thêm dropdown **Dự án · Model** trên `OrderPackingPage.jsx` + badge phân biệt màu.
- [ ] Tạo modal `ModelManagerModal.jsx` (dán link → tự tách ID → kiểm tra kết nối → lưu / archive).
- [ ] Viết bộ unit test đầy đủ (`tests/multiModelRegistry.test.mjs`):
  - Tách `spreadsheetId` từ mọi dạng link & chặn link rác/injection.
  - Validate trùng `modelKey` / trùng `spreadsheetId`.
  - Kiểm tra `switchModel` reset sạch state/filter/copy selection, không lẫn dữ liệu giữa `CGY4`, `4CS4`, `PKK4`.
  - Kiểm tra backend bắt buộc `verifyAdminJwt` cho `upsertModel` & `archiveModel`.
  - Kiểm tra tương thích ngược khi chưa có tab `_Models`.
  - Kiểm tra `archive` ẩn khỏi dropdown mặc định nhưng khôi phục lại được.

### Giai đoạn 2 — Tự động hóa & nâng cao *(khi đã dùng ổn định Giai đoạn 1)*
- [ ] **Tự nhận diện tên 3 sheet** (`A1`, `Plan ship`, `Check sheet PK`) khi dán link file mới (đỡ phải chọn tay).
- [ ] **Sao chép mapping cột 1 click** từ `CGY4` sang `4CS4` / `PKK4`.
- [ ] **Phân quyền theo từng Model** (nếu sau này muốn Leader `4CS4` chỉ sửa được file `4CS4`).
- [ ] **Trang Tổng quan đa Model**: tổng hợp SL & số pallet cần đóng trong ngày của cả `CGY4`, `4CS4`, `PKK4` trên 1 màn hình.

---

## 8. Gợi ý chuẩn hóa tên file & thư mục Google Drive

```mermaid
flowchart TD
    ROOT["Order Packing (Thư mục gốc trên Drive)"]
    ROOT --> SYS["00_He_Thong (File DB chung: Users, _Models)"]
    ROOT --> P26["P26"]
    ROOT --> P27["P27 (Dự án tương lai)"]
    P26 --> C1["P26 CGY4 Order Packing"]
    P26 --> C2["P26 4CS4 Order Packing"]
    P26 --> C3["P26 PKK4 Order Packing"]
    P27 --> C4["P27 CGY4 Order Packing"]
```

Nên đặt theo quy tắc thống nhất:

```text
[Dự án] [Model] Order Packing
Ví dụ:
  P26 CGY4 Order Packing
  P26 4CS4 Order Packing
  P26 PKK4 Order Packing
  P27 CGY4 Order Packing
```

Khi lưu trên Google Drive, gom theo từng thư mục dự án (`P26/`, `P27/`) để bàn giao cho người mới cực kỳ dễ hiểu.
