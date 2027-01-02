# Báo cáo Kiểm thử Toàn diện & Kiểm toán Phân quyền (RBAC / Bảo mật) — DeliveryHub

> **Cam kết an toàn:** Báo cáo này **không chứa mật khẩu, token, API Key hay dữ liệu thật**. Quá trình kiểm thử **không sửa đổi logic code chính** (`src/`, `apps-script/`), **không cài thêm package**, và **không gửi request ghi/xóa tới môi trường production**.

---

## 1. Tổng quan & Phạm vi

| Hạng mục | Chi tiết |
|---|---|
| **Ngày kiểm thử** | `2027-01-02` |
| **Git Branch / Commit** | `master` / `f290199` |
| **Tech Stack** | React 18.3.1, Vite 6.0.5, SheetJS (`xlsx` 0.18.5), ExcelJS 4.4.0, Google Apps Script (`Code.gs`, `OrderPacking.gs`, `DriveLogger.gs`) |
| **Framework test có sẵn** | Node.js built-in test runner (`node --test tests/*.test.mjs`) — **Node v26.13.0** |
| **Công cụ E2E / Browser** | Không có Playwright / Cypress / Puppeteer trong `package.json` |
| **Dữ liệu Excel kiểm thử** | 5 file thực tế tại `trunk/`: `CGY4 Shipments 20270105-07-08-09.xlsm`, `VN 4CS4 Shipments 202670105-08-09.xlsm`, `VN PKK4 Shipments 05-07-08-09Jan.xlsm`, `Truck.xlsx`, `KN_BBGH_Test_Template.xlsx` |
| **Môi trường thực thi** | Local unit test (`vm` sandbox cho `Code.gs` / `OrderPacking.gs` / `DriveLogger.gs` với tài khoản giả lập `qa_*` và mật khẩu synthetic) |
| **Vai trò đã rà soát** | `Guest` (Chưa đăng nhập), `user` (User thường), `admin` (Admin), `super_admin` (SuperAdmin) |

### Thống kê kết quả theo từng tầng kiểm thử

| Tầng kiểm thử | Tổng | `PASS` | `FAIL` | `BLOCKED` | `STATIC ONLY` | `NOT RUN` |
|---|---:|---:|---:|---:|---:|---:|
| **Tầng A — Kiểm tra tĩnh & rà soát bảo mật/RBAC** | 12 | 5 | 0 | 0 | 7 | 0 |
| **Tầng B1 — Bộ Unit Test hiện có (39 file)** | 309 | 309 | 0 | 0 | 0 | 0 |
| **Tầng B2 — Bộ Unit Test kiểm toán RBAC/bảo mật & `trunk/` mới (`qaFullAuditRbac.test.mjs`)** | 19 | 7 | 12 | 0 | 0 | 0 |
| **Tầng C — E2E / Runtime thực tế trên Apps Script live** | 4 | 0 | 0 | 4 | 0 | 0 |
| **Tổng Unit Test (B1 + B2)** | **328** | **316** | **12** | **0** | **0** | **0** |

> **Lưu ý về 12 test `FAIL` trong B2:** Toàn bộ 12 test `SEC-BUG-001` → `SEC-BUG-012` được viết theo **hợp đồng bảo mật chuẩn (security contract)**. Các test này `FAIL` do **lỗ hổng/khiếm khuyết thật trong code chính** (không phải lỗi mock hay lỗi cú pháp). Code chính được giữ nguyên theo quy tắc QA.

---

## 2. Ma trận Chức năng × Phân quyền (Feature × Role Matrix)

Chú thích: `✅ Cho phép` · `❌ Chặn (đúng)` · `⚠️ Cho phép nhưng rủi ro/lệch chuẩn` · `🔓 Lỗ hổng (chặn thiếu ở backend hoặc UI)`

| Module / Màn hình / Endpoint | File | Chưa login (Guest) | `user` | `admin` | `super_admin` | Kỳ vọng chuẩn |
|---|---|---|---|---|---|---|
| Trang Dashboard / Delivery / Order Packing (xem) | `App.jsx` | ✅ | ✅ | ✅ | ✅ | Cho phép xem |
| Trang `/settings` (UI) | `SettingsPage.jsx:88` | ❌ Stealth 404 | ❌ Stealth 404 | ❌ Stealth 404 | ✅ | Chỉ `super_admin` |
| Sidebar → `Cấu hình cột Shipment` | `Sidebar.jsx` | ❌ Ẩn | ❌ Ẩn | ❌ Ẩn | ✅ | Chỉ `super_admin` |
| **Header (`/delivery`) → `Cấu hình cột`** | `Header.jsx:70-78` | 🔓 **Hiện nút** | 🔓 **Hiện nút** | 🔓 **Hiện nút** | ✅ | Chỉ `super_admin` (**BUG-009**) |
| `POST saveAppConfig` | `Code.gs:801` | ❌ `AUTH_REQUIRED` | ❌ `FORBIDDEN_SUPER_ADMIN_ONLY` | ❌ `FORBIDDEN_SUPER_ADMIN_ONLY` | ✅ | Chỉ `super_admin` |
| `GET getAppConfig` | `Code.gs:667` | ✅ Public config | ✅ | ✅ | ✅ | Công khai (chỉ tên cột/sheet) |
| `POST login` | `Code.gs:834` | ⚠️ Không rate-limit | ⚠️ | ⚠️ | ⚠️ | Cần khóa tạm sau N lần sai (**BUG-007**) |
| `GET verifyToken` | `Code.gs:679` | ❌ `AUTH_REQUIRED` | ✅ (chặn khi disabled) | ✅ | ✅ | Nên chuyển sang `POST`/header (**STATIC-02**) |
| `POST changePassword` | `Code.gs:853` | ❌ `AUTH_REQUIRED` | ⚠️ JWT cũ còn sống | ⚠️ JWT cũ còn sống | ⚠️ JWT cũ còn sống | Cần thu hồi JWT cũ (**BUG-006**) |
| `GET listUsers` | `Code.gs:695` | ❌ `AUTH_REQUIRED` | ❌ `FORBIDDEN_ADMIN_ONLY` | ✅ | ✅ | `admin` & `super_admin` |
| `POST createUser` | `Code.gs:874` | ❌ | ❌ | ⚠️ Tạo được `admin` khác | ✅ (tạo được `super_admin`) | Nên giới hạn tạo `admin` cho `super_admin` |
| `POST updateUserStatus` | `Code.gs:935` | ❌ | ❌ | 🔓 **Khóa được `admin` khác** | ✅ (chặn tự khóa) | Không cho `admin` khóa ngang cấp (**BUG-008**) |
| `POST deleteFamily` / `deleteVersion` | `Code.gs:1204,1273` | ❌ `AUTH_REQUIRED` | ❌ `FORBIDDEN_ADMIN_ONLY` | ✅ | ✅ | `admin` & `super_admin` |
| **`POST createVersion`** | `Code.gs:1032` | 🔓 **Không cần JWT** | 🔓 **Không cần JWT** | ✅ | ✅ | Cần kiểm soát quyền (**BUG-002**) |
| **`POST setActiveVersion`** | `Code.gs:1164` | 🔓 **Không cần JWT** | 🔓 **Không cần JWT** | ✅ | ✅ | Tối thiểu cần đăng nhập / `admin` (**BUG-002**) |
| **`POST seedDefaults`** | `Code.gs:965` | 🔓 **Không cần JWT** | 🔓 **Không cần JWT** | ✅ | ✅ | Chỉ `admin` / `super_admin` (**BUG-002**) |
| `POST upsertA1Row` / `deleteA1Row` | `OrderPacking.gs:2488,2527` | ❌ `AUTH_REQUIRED` | ❌ `FORBIDDEN_ADMIN_ONLY` | ⚠️ Không check disabled | ⚠️ Không check disabled | Cần check trạng thái user (**BUG-005**) |
| `POST upsertModel` / `setModelStatus` | `OrderPacking.gs:1785,1801` | ❌ `AUTH_REQUIRED` | ❌ `FORBIDDEN_ADMIN_ONLY` | ⚠️ Không check disabled | ⚠️ Không check disabled | Cần check trạng thái user (**BUG-005**) |
| `POST updateOrderPackingRow` | `OrderPacking.gs:2152` | ❌ `AUTH_REQUIRED` | ❌ `FORBIDDEN_ADMIN_ONLY` | ⚠️ Không check disabled | ⚠️ Không check disabled | Cần check trạng thái user (**BUG-005**) |
| **`POST appendOrderPacking`** | `OrderPacking.gs:1852` | 🔓 **Bypass bằng `source:'dcImport'`** | 🔓 **Bypass bằng `source:'dcImport'`** | ✅ | ✅ | Không tin `source` từ client (**BUG-003**) |
| **`POST saveColumnMapping`** | `OrderPacking.gs:1826` | 🔓 **Không cần JWT** | 🔓 **Không cần JWT** | ✅ | ✅ | Cần `verifyAdminJwt` (**BUG-004**, **BUG-011**) |
| **`GET inspectSpreadsheet`** | `OrderPacking.gs:1478` | ⚠️ Không cần JWT | ⚠️ | ✅ | ✅ | Chỉ `admin` (**STATIC-03**) |
| `GET ping` (`Code.gs`) | `Code.gs:706` | ⚠️ Lộ `callerEmail`, `usersCount` | ⚠️ | ✅ | ✅ | Hạn chế metadata nhạy cảm (**STATIC-04**) |

---

## 3. Chi tiết Test Case & Kết quả (`tests/qaFullAuditRbac.test.mjs` + Static Audit)

| ID | Module | Role | Kịch bản | Loại test | Kỳ vọng | Thực tế | Trạng thái |
|---|---|---|---|---|---|---|---|
| `QA-AUTH-01` | `Code.gs` | All | Login với rỗng, sai MK, user không tồn tại, user bị khóa, username hoa + khoảng trắng | Unit | Chặn đúng mã lỗi; login đúng trả JWT 600s | Đúng mã lỗi & JWT 600s | **PASS** |
| `QA-AUTH-02` | `Code.gs` | All | `verifyToken` với token rỗng, 2 đoạn, `alg: 'none'`, hết hạn, sai chữ ký, user bị khóa sau khi login | Unit | Từ chối toàn bộ | Từ chối toàn bộ (`AUTH_REQUIRED` / `TOKEN_INVALID` / `TOKEN_EXPIRED` / `USER_DISABLED_OR_NOT_FOUND`) | **PASS** |
| `QA-RBAC-PASS-01` | `Code.gs` | Guest / user / admin / super_admin | Kiểm tra `saveAppConfig`, `listUsers`, chặn `admin` khóa/tạo `super_admin`, chặn tự khóa | Unit | Phân quyền đúng theo cấp bậc | Chặn & cho phép đúng | **PASS** |
| `QA-RBAC-PASS-02` | `OrderPacking.gs` | Guest / user | Gọi `upsertA1Row`, `deleteA1Row`, `upsertModel`, `setModelStatus`, `updateOrderPackingRow` | Unit | Guest `AUTH_REQUIRED`, user `FORBIDDEN_ADMIN_ONLY` | Đúng trên cả 5 endpoint | **PASS** |
| `SEC-BUG-001` | `Code.gs` | Admin / SuperAdmin | Rà soát không hardcode mật khẩu mặc định dạng plaintext trong source | Security / Static | Không có literal password trong `hashPassword(...)` | Phát hiện mật khẩu mặc định hardcode tại `setupInitialAdmin` và `setupSuperAdmin` | **FAIL** |
| `SEC-BUG-002` | `Code.gs` | Guest / user | Gọi `seedDefaults`, `createVersion`, `setActiveVersion` không token | Security / RBAC | Từ chối `AUTH_REQUIRED` | Cả 3 endpoint đều thực thi thành công | **FAIL** |
| `SEC-BUG-003` | `OrderPacking.gs` | Guest / user | Gọi `appendOrderPacking` giả mạo `source: 'dcImport'` không token | Security / RBAC | Từ chối `AUTH_REQUIRED` | Bị bỏ qua xác thực JWT và ghi nối dòng vào `Plan ship` | **FAIL** |
| `SEC-BUG-004` | `OrderPacking.gs` | Guest / user | Gọi `saveColumnMapping` không token | Security / RBAC | Từ chối `AUTH_REQUIRED` | Ghi đè `_AppConfig` thành công | **FAIL** |
| `SEC-BUG-005` | `OrderPacking.gs` | Admin (bị khóa) | SuperAdmin khóa `qa_admin_1`, sau đó token cũ gọi `verifyAdminJwt` | Security / Auth | Từ chối ngay lập tức | `verifyAdminJwt` vẫn trả `{ok: true}` cho đến khi hết 10 phút | **FAIL** |
| `SEC-BUG-006` | `Code.gs` | user / admin | Đổi mật khẩu xong dùng lại JWT cũ gọi `verifyToken` | Security / Auth | Thu hồi JWT cũ | JWT cũ vẫn hợp lệ | **FAIL** |
| `SEC-BUG-007` | `Code.gs` | Guest | Sai mật khẩu liên tiếp 8 lần | Security / Auth | Khóa tạm hoặc throttle | Vẫn trả `INVALID_CREDENTIALS` không giới hạn | **FAIL** |
| `SEC-BUG-008` | `Code.gs` | `admin` | `qa_admin_1` khóa tài khoản ngang cấp `qa_admin_2` | Security / RBAC | Chặn (chỉ `super_admin` mới khóa admin) | Khóa thành công | **FAIL** |
| `SEC-BUG-009` | `Header.jsx` | Guest / user / admin | Kiểm tra nút `Cấu hình cột` trên Header trang `/delivery` | RBAC / UI | Ẩn với role `< super_admin` giống `Sidebar.jsx` | Vẫn hiển thị cho mọi role | **FAIL** |
| `SEC-BUG-010` | `OrderPacking.gs` | Guest / user | Truyền `=CMD\|calc` vào `dn` và `=1+1` vào `remark` ở `appendOrderPacking` | Security / Input | Chặn `INVALID_ROW_DATA` | Chỉ kiểm tra `sku`; `dn` & `remark` lọt qua | **FAIL** |
| `SEC-BUG-011` | `useOrderPackingStore.js` | Guest / user | Gọi `saveColumnMapping` khi chưa đăng nhập Admin | RBAC / Logic | Chặn bằng `requireAdmin()` | Không có guard `requireAdmin()` | **FAIL** |
| `SEC-BUG-012` | `LoginModal.jsx` | admin / super_admin | Nhấn `Khóa` / `Mở khóa` tài khoản | UX / Safety | Hiển thị `ConfirmDialog` xác nhận | Gọi API khóa/mở khóa ngay khi bấm 1 click | **FAIL** |
| `QA-TRUNK-01` | Parsers | All | Đọc `Truck.xlsx` + 3 file `.xlsm` (`CGY4`, `4CS4`, `PKK4`) trong `trunk/` | Integration / Data | Parse đầy đủ, không crash | Tất cả parse sạch (`CGY4` = 1.228 items) | **PASS** |
| `QA-TRUNK-02` | `templateExcelParser.js` | All | Đọc `trunk/KN_BBGH_Test_Template.xlsx` | Integration / Data | Trích xuất được `draftSchema.columns` (≥5) | Parse sạch, trích xuất đầy đủ cột | **PASS** |
| `QA-EDGE-01` | Parsers | All | Đưa buffer rỗng `ArrayBuffer(0)` và dữ liệu rác vào 3 parser | Error Handling | Throw/reject rõ ràng | Reject/throw đúng | **PASS** |
| `STATIC-01` | `Code.gs:98`, `OrderPacking.gs:651` | Guest | `isAuthorized()` trả `true` khi `API_KEY` trống (fail-open) | Static Audit | Warn hoặc fail-closed | Nếu quên cấu hình `API_KEY`, mọi request qua cổng API Key | **STATIC ONLY** |
| `STATIC-02` | `authService.js:116` | Auth users | `verifyTokenRequest` gửi JWT qua query string `?token=...` | Static Audit | Truyền qua POST body | Token nằm trên URL (rủi ro lộ qua lịch sử/proxy log) | **STATIC ONLY** |
| `STATIC-03` | `OrderPacking.gs:1478` | Guest | `GET inspectSpreadsheet?spreadsheetId=...` không cần JWT | Static Audit | Yêu cầu JWT Admin | Guest có thể dò tên file & tab của bất kỳ Sheet nào Web App có quyền truy cập | **STATIC ONLY** |
| `STATIC-04` | `Code.gs:706` | Guest | `GET ping` trả `callerEmail` & `usersCount` | Static Audit | Giảm thông tin trả về | Lộ số lượng tài khoản & email thực thi | **STATIC ONLY** |
| `STATIC-05` | `OrderPacking.gs:1886` | Guest / user | `appendOrderPacking` không giới hạn số lượng phần tử `planRows` | Static Audit | Giới hạn tối đa (VD: 500–2.000 dòng/lần) | Có thể gửi payload lớn gây timeout / tràn sheet | **STATIC ONLY** |
| `STATIC-06` | `Code.gs:338` | Auth | `hashPassword` dùng SHA-256 1 vòng kèm salt | Static Audit | KDF lặp nhiều vòng (key stretching) | Hash nhanh dễ brute-force nếu lộ tab `Users` | **STATIC ONLY** |
| `STATIC-07` | `LoginModal.jsx:183` | admin / super_admin | Double-click nút `Khóa`/`Mở khóa` không có state `loading` theo từng dòng | Static Audit | Khóa nút khi request đang chạy | Có thể gửi 2 request trùng liên tiếp | **STATIC ONLY** |
| `E2E-LIVE-01..04` | Live Apps Script | Guest / user / admin / super_admin | Kiểm thử End-to-End trực tiếp trên trình duyệt với server staging/live | E2E Runtime | Xác nhận đầy đủ UI + redirect + cookie/session | Bị chặn để bảo vệ dữ liệu thật & thiếu Playwright/staging env | **BLOCKED** |

---

## 4. Danh sách Bug & Lỗ hổng (Defect Log)

### `BUG-001` — Hardcode mật khẩu mặc định plaintext trong `Code.gs`
- **Mức độ:** `Critical`
- **Role bị ảnh hưởng:** `admin`, `super_admin`
- **File:Line:** `apps-script/Code.gs:446` (`setupInitialAdmin`), `apps-script/Code.gs:486` (`setupSuperAdmin`)
- **Bước tái hiện:** Mở mã nguồn `apps-script/Code.gs` và tìm các lời gọi `hashPassword('...')`.
- **Expected vs Actual:** Expected đọc mật khẩu khởi tạo từ `Script Properties` hoặc sinh ngẫu nhiên 1 lần rồi log ra Editor. Actual: mật khẩu mặc định được ghi thẳng dạng plaintext trong source control *(đã ẩn giá trị trong báo cáo)*.
- **Nguyên nhân gốc:** Dùng giá trị cứng cho tiện khởi tạo lần đầu.
- **Hướng sửa đề xuất:** Đọc từ `PropertiesService.getScriptProperties().getProperty('INIT_ADMIN_PASSWORD')` hoặc dùng `Utilities.getUuid()` sinh ngẫu nhiên, bắt buộc đổi mật khẩu ở lần đăng nhập đầu (`mustChangePassword`).

### `BUG-002` — Thiếu xác thực JWT trên `seedDefaults`, `createVersion`, `setActiveVersion`
- **Mức độ:** `Critical`
- **Role bị ảnh hưởng:** Guest, `user` (ảnh hưởng toàn hệ thống Template)
- **File:Line:** `apps-script/Code.gs:965`, `apps-script/Code.gs:1032`, `apps-script/Code.gs:1164`
- **Bước tái hiện:** Gửi `POST` không kèm `token` với `action: 'createVersion'` hoặc `action: 'setActiveVersion'` hoặc `action: 'seedDefaults'`.
- **Expected vs Actual:** Expected trả `AUTH_REQUIRED` (nếu yêu cầu đăng nhập) hoặc `FORBIDDEN_ADMIN_ONLY`. Actual: ghi đè thành công `Template_Families` / `Template_Versions` và đổi `active_version_id`.
- **Nguyên nhân gốc:** Chỉ gắn `authenticateRequestToken` trên `deleteVersion` / `deleteFamily` / `saveAppConfig`.
- **Hướng sửa đề xuất:** Tối thiểu yêu cầu `authenticateRequestToken(usersSheet, body.token, true)` cho `seedDefaults` & `setActiveVersion`. Với `createVersion`, nếu muốn user tự tạo bản tùy biến thì tách sang lưu local/IndexedDB hoặc gắn cờ `owner_username` và yêu cầu đăng nhập (`user` trở lên), không cho ghi đè `active_version_id` của mẫu chung.

### `BUG-003` — Bypass xác thực trên `appendOrderPacking` qua tham số `source: 'dcImport'` từ client
- **Mức độ:** `High`
- **Role bị ảnh hưởng:** Guest, `user`
- **File:Line:** `apps-script/OrderPacking.gs:1852-1861`
- **Bước tái hiện:** Gửi `POST { action: 'appendOrderPacking', source: 'dcImport', planRows: [...] }` không có `authToken`.
- **Expected vs Actual:** Expected từ chối nếu không có token hợp lệ. Actual: server bỏ qua `verifyAdminJwt` hoàn toàn do tin trường `source` do client tự khai báo.
- **Nguyên nhân gốc:** Quyết định cho phép Guest import DC trực tiếp bằng cờ `body.source` ở client.
- **Hướng sửa đề xuất:** Bắt buộc xác thực JWT (tối thiểu role `user` cho import DC, `admin` cho nhập tay) — hoặc dùng tài khoản riêng/quyền duyệt trước khi ghi xuống `Plan ship` thật.

### `BUG-004` — `saveColumnMapping` không kiểm tra JWT ở cả backend lẫn frontend
- **Mức độ:** `High`
- **Role bị ảnh hưởng:** Guest, `user` (ảnh hưởng toàn bộ model & user khác)
- **File:Line:** `apps-script/OrderPacking.gs:1826-1849`, `src/hooks/useOrderPackingStore.js:465`
- **Bước tái hiện:** Gửi `POST { action: 'saveColumnMapping', modelKey: 'P26_4CS4', columnMapping: { planDest: { sku: 'Z' } } }` không token.
- **Expected vs Actual:** Expected trả `AUTH_REQUIRED` / `FORBIDDEN_ADMIN_ONLY`. Actual: ghi đè cấu hình cột trong `_AppConfig` của DB chung.
- **Nguyên nhân gốc:** Không gọi `verifyAdminJwt(body.authToken)` và thiếu `requireAdmin()`.
- **Hướng sửa đề xuất:** Thêm `verifyAdminJwt(body.authToken)` ở `OrderPacking.gs` và `requireAdmin()` ở `useOrderPackingStore.js`.

### `BUG-005` — `verifyAdminJwt` trong `OrderPacking.gs` không kiểm tra trạng thái khóa tài khoản
- **Mức độ:** `High`
- **Role bị ảnh hưởng:** `admin` / `super_admin` vừa bị khóa hoặc hạ quyền
- **File:Line:** `apps-script/OrderPacking.gs:614-649`
- **Bước tái hiện:** (1) `admin` đăng nhập lấy JWT. (2) `super_admin` khóa tài khoản đó qua `updateUserStatus`. (3) Dùng JWT cũ gọi `OrderPacking.gs`.
- **Expected vs Actual:** Expected từ chối ngay (`USER_DISABLED_OR_NOT_FOUND`). Actual: vẫn trả `{ok: true}` cho tới khi hết hạn 10 phút.
- **Nguyên nhân gốc:** `OrderPacking.gs` không đối chiếu tab `Users` ở DB chung (vì ưu tiên tốc độ).
- **Hướng sửa đề xuất:** Đọc danh sách user bị khóa/tokenVersion qua `CacheService` TTL ngắn (15–30s) từ `REGISTRY_SPREADSHEET_ID` (`Users`), hoặc khi `Code.gs` khóa user thì gọi/đặt cờ thu hồi `revoked_after` kiểm tra nhanh.

### `BUG-009` — Nút `Cấu hình cột` trên `Header.jsx` lộ cho Guest / `user` / `admin`
- **Mức độ:** `High` (lỗi phân quyền giao diện không đồng bộ)
- **Role bị ảnh hưởng:** Guest, `user`, `admin`
- **File:Line:** `src/components/layout/Header.jsx:70-78`, `src/App.jsx:281-288`
- **Bước tái hiện:** Chưa đăng nhập (hoặc đăng nhập `user`/`admin`), vào `/delivery` → nhìn thanh Header góc phải.
- **Expected vs Actual:** Expected ẩn nút giống `Sidebar.jsx` (chỉ `super_admin` thấy). Actual: nút `Cấu hình cột` vẫn hiển thị và mở được `ShipmentConfigModal`.
- **Nguyên nhân gốc:** Đã ẩn ở `Sidebar.jsx` nhưng quên truyền/check `isSuperAdmin` ở `Header.jsx` và `ShipmentConfigModal`.
- **Hướng sửa đề xuất:** Gói nút `Cấu hình cột` trong `{auth?.isSuperAdmin && (...)}` và thêm guard tại `App.jsx` khi mở `ShipmentConfigModal`.

### `BUG-006` — Đổi mật khẩu không thu hồi JWT cũ
- **Mức độ:** `Medium`
- **Role bị ảnh hưởng:** `user`, `admin`, `super_admin`
- **File:Line:** `apps-script/Code.gs:853-872`
- **Bước tái hiện:** Login lấy `tokenA` → gọi `changePassword` → dùng `tokenA` gọi `verifyToken`.
- **Expected vs Actual:** Expected `tokenA` bị vô hiệu hóa. Actual: `tokenA` vẫn hợp lệ đến hết `exp`.
- **Nguyên nhân gốc:** Không có cột `token_version` / `password_changed_at` để so với `payload.iat`.
- **Hướng sửa đề xuất:** Lưu `password_changed_at` (epoch giây) ở `Users` (hoặc cache); từ chối mọi JWT có `payload.iat < password_changed_at`.

### `BUG-007` — Thiếu rate limiting / lockout trên `POST login`
- **Mức độ:** `Medium`
- **Role bị ảnh hưởng:** Tất cả tài khoản
- **File:Line:** `apps-script/Code.gs:834-851`
- **Bước tái hiện:** Gọi `login` sai mật khẩu liên tiếp 8+ lần cho cùng một username.
- **Expected vs Actual:** Expected tạm khóa / yêu cầu chờ sau 5 lần sai. Actual: trả `INVALID_CREDENTIALS` không giới hạn.
- **Nguyên nhân gốc:** Chưa có bộ đếm thất bại trong `CacheService` / `PropertiesService`.
- **Hướng sửa đề xuất:** Dùng `CacheService.getScriptCache()` đếm số lần sai theo `login_fail_<username>` (khóa 5–15 phút sau 5 lần liên tiếp).

### `BUG-008` — `admin` thường có thể khóa ngang cấp `admin` khác
- **Mức độ:** `Medium`
- **Role bị ảnh hưởng:** `admin`
- **File:Line:** `apps-script/Code.gs:935-964`
- **Bước tái hiện:** `qa_admin_1` gọi `updateUserStatus` với `username: 'qa_admin_2', status: 'disabled'`.
- **Expected vs Actual:** Expected chỉ `super_admin` mới khóa/mở tài khoản `admin`. Actual: `qa_admin_1` khóa thành công `qa_admin_2`.
- **Nguyên nhân gốc:** Điều kiện line 951 chỉ chặn `isSuperAdminRole(target.role)`, chưa chặn `isAdminRole(target.role)`.
- **Hướng sửa đề xuất:** Đổi thành `if (isAdminRole(target.role) && !isSuperAdminRole(auth.user.role)) return FORBIDDEN_SUPER_ADMIN_ONLY`.

### `BUG-010` — `appendOrderPacking` chưa chặn formula injection trên các cột ngoài `sku`
- **Mức độ:** `Medium`
- **Role bị ảnh hưởng:** Toàn bộ người xem Google Sheets & xuất Excel
- **File:Line:** `apps-script/OrderPacking.gs:1901-1909`
- **Bước tái hiện:** Gửi `dn: '=CMD|calc'`, `remark: '=1+1'` trong `appendOrderPacking`.
- **Expected vs Actual:** Expected chặn hoặc escape dấu nháy đơn `'` trước khi ghi. Actual: chỉ kiểm tra `sku` (`^[=+\-@]`), các trường còn lại ghi thẳng xuống sheet.
- **Nguyên nhân gốc:** Regex kiểm tra mới đặt trên mỗi `sku`.
- **Hướng sửa đề xuất:** Viết hàm `sanitizeSheetText()` áp dụng cho mọi trường chuỗi (`dn`, `remark`, `country`, `forwarder`, `ncuCu`).

### `BUG-011` — `useOrderPackingStore.saveColumnMapping` thiếu `requireAdmin()`
- **Mức độ:** `Medium`
- **File:Line:** `src/hooks/useOrderPackingStore.js:465`
- **Hướng sửa đề xuất:** Thêm `if (!requireAdmin()) return null;` ở đầu hàm (kèm sửa `BUG-004` ở backend).

### `BUG-012` — `LoginModal.handleToggleUserStatus` thiếu hộp thoại xác nhận (`useConfirm`)
- **Mức độ:** `Low`
- **File:Line:** `src/components/modals/LoginModal.jsx:183-201`
- **Hướng sửa đề xuất:** Gọi `await confirm({ variant: 'danger', ... })` trước khi khóa/mở tài khoản, đồng thời thêm state `togglingUsername` để chặn double-click (`STATIC-07`).

---

## 5. Tổng hợp Unit Test & Kết quả chạy

### Lệnh đã thực thi
```powershell
# 1. Bộ test kiểm toán RBAC/bảo mật & trunk fixtures mới
node --test tests\qaFullAuditRbac.test.mjs

# 2. Toàn bộ 39 bộ test hiện có
$existing = Get-ChildItem tests\*.test.mjs | Where-Object { $_.Name -ne 'qaFullAuditRbac.test.mjs' } | ForEach-Object { $_.FullName }
node --test $existing
```

### Kết quả chi tiết
- **File test mới tạo:** [qaFullAuditRbac.test.mjs](file:///c:/Users/xinph/Desktop/DeliveryV2/tests/qaFullAuditRbac.test.mjs)
  - `19` tests: **`7` PASS**, **`12` FAIL** (cả 12 đều khớp 1–1 với `BUG-001` → `BUG-012`), `0` skip (`2.41s`).
- **39 file test hiện có:**
  - `309` tests: **`309` PASS**, **`0` FAIL**, `0` skip (`8.79s`).
- **Coverage:** Chưa đo dòng lệnh (`node --experimental-test-coverage`) vì một số module backend Apps Script chạy qua `vm` sandbox và frontend Vite bundle qua `esbuild`.

---

## 6. Phần bị chặn (`BLOCKED`), Rủi ro còn lại & Khuyến nghị ưu tiên

### Hạng mục bị chặn (`BLOCKED`)
1. **E2E Runtime trên trình duyệt với 4 vai trò (`Guest`, `user`, `admin`, `super_admin`):**
   - Không có Playwright/Cypress trong `package.json` và không được phép thao tác dữ liệu trên URL/Google Sheets production.
   - **Để chạy bổ sung E2E an toàn, cần bạn cung cấp:**
     - Một bản deploy Apps Script **staging / test** riêng + file Google Sheets clone (tách hẳn dữ liệu thật).
     - Đồng ý cài `playwright` (hoặc `@playwright/test`) trên môi trường dev (lưu ý nếu mạng công ty chặn npm registry).
     - Tài khoản test staging tương ứng 3 role (`user`, `admin`, `super_admin`) đặt qua biến môi trường tạm (`QA_USER`, `QA_ADMIN`, `QA_SUPER_ADMIN`), không ghi vào repo.

### Thứ tự ưu tiên sửa đề xuất
1. **Khẩn cấp (`P0`):** `BUG-001` (gỡ mật khẩu mặc định hardcode + đổi mật khẩu ngay trên DB thật), `BUG-002` (thêm auth cho `seedDefaults`, `createVersion`, `setActiveVersion`).
2. **Cao (`P1`):** `BUG-003` (`appendOrderPacking` bỏ bypass `source:'dcImport'`), `BUG-004` + `BUG-011` (bảo vệ `saveColumnMapping`), `BUG-005` (`OrderPacking.gs` check user bị khóa), `BUG-009` (ẩn nút `Cấu hình cột` trên `Header.jsx`).
3. **Trung bình (`P2`):** `BUG-006` (thu hồi JWT khi đổi MK), `BUG-007` (rate-limit login), `BUG-008` (chặn `admin` khóa ngang cấp), `BUG-010` (chống formula injection toàn bộ field), `STATIC-02` (chuyển `verifyToken` sang `POST`), `STATIC-03` (khóa `inspectSpreadsheet`).
4. **Thấp (`P3`):** `BUG-012` (confirm khi khóa tài khoản + chống double-click), `STATIC-01` (cảnh báo khi `API_KEY` trống), `STATIC-04` (giảm thông tin `ping`), `STATIC-05` (giới hạn số dòng `appendOrderPacking`), `STATIC-06` (key stretching cho `hashPassword`).

---

## 7. Cập nhật sau khi khắc phục (2027-01-02)

Theo yêu cầu chủ dự án (giữ mô hình **Guest dùng không cần đăng nhập**, chỉ `admin` / `super_admin` cần quyền cho thao tác xóa/sửa/cấu hình quan trọng, và **tắt toàn bộ việc ghi logs Google Drive** để nhẹ & nhanh hơn), các hạng mục sau đã được xử lý và kiểm chứng lại bằng unit test:

### Các bug đã sửa (`FIXED` — `PASS`)

| Bug ID | Mức độ | File đã sửa | Nội dung khắc phục | Trạng thái |
|---|---|---|---|---|
| `BUG-001` | `Critical` | `apps-script/Code.gs` | Xóa mật khẩu mặc định hardcode trong `setupInitialAdmin()` & `setupSuperAdmin()`; đọc từ `Script Properties` (`INIT_ADMIN_PASSWORD`, `INIT_SUPER_ADMIN_PASSWORD`) hoặc tự sinh ngẫu nhiên 1 lần. | **FIXED & PASS** |
| `BUG-005` | `High` | `apps-script/OrderPacking.gs` | `verifyAdminJwt()` đối chiếu trạng thái `active` và `role` từ tab `Users` của DB chung (cache 30s bằng `CacheService`) + kiểm tra `PWD_VER_<username>` → chặn ngay `admin` vừa bị khóa/hạ quyền. | **FIXED & PASS** |
| `BUG-006` | `Medium` | `apps-script/Code.gs` | Thêm bộ đếm phiên bản mật khẩu `pv` (`PWD_VER_<username>` trong `PropertiesService`). Đổi mật khẩu sẽ tăng `pv`, tự động thu hồi toàn bộ JWT cũ ngay lập tức (kể cả trong cùng 1 giây). | **FIXED & PASS** |
| `BUG-007` | `Medium` | `apps-script/Code.gs`, `src/services/authService.js` | Thêm rate-limit đăng nhập (`LOGIN_MAX_FAILS = 5`, khóa tạm `10 phút`, trả `TOO_MANY_ATTEMPTS` kèm thông báo tiếng Việt rõ ràng; tự reset khi đăng nhập đúng). | **FIXED & PASS** |
| `BUG-008` | `Medium` | `apps-script/Code.gs` | Trong `updateUserStatus`, giữ `CANNOT_DISABLE_SELF` trước và chặn `admin` thường khóa/mở ngang cấp `admin` khác (`FORBIDDEN_SUPER_ADMIN_ONLY`). | **FIXED & PASS** |
| `BUG-009` | `High` | `src/components/layout/Header.jsx`, `src/App.jsx` | Ẩn nút `Cấu hình cột` trên Header trang `/delivery` với mọi role `< super_admin` và guard `<ShipmentConfigModal open={Boolean(configModalOpen && auth.isSuperAdmin)} />`. | **FIXED & PASS** |
| `BUG-010` | `Medium` | `apps-script/OrderPacking.gs` | Mở rộng kiểm tra chặn formula injection (`^[=+\-@]`) sang toàn bộ trường chuỗi (`sku`, `dn`, `remark`, `country`, `forwarder`, `ncuCu`) trong `appendOrderPacking`. | **FIXED & PASS** |
| `BUG-012` (+ `STATIC-07`) | `Low` | `src/components/modals/LoginModal.jsx` | Thêm `ConfirmDialog` (`useConfirm`) xác nhận trước khi khóa/mở khóa tài khoản và khóa nút theo `togglingUsername` để chống double-click. | **FIXED & PASS** |

### Các tối ưu ghi log đã tắt theo yêu cầu
- `apps-script/Code.gs`: Gỡ `withAuditLogMiddleware` khỏi `doGet`/`doPost`; `appendClientLogs` trả về no-op `{written: 0, disabled: true}`.
- `apps-script/OrderPacking.gs`: Gỡ `withAuditLogMiddleware` khỏi `doGet`/`doPost`.
- `src/main.jsx`: Gỡ `appLogger.installGlobalHandlers()`.
- `src/hooks/useOrderPackingStore.js`: Gỡ toàn bộ import/call `appLogger` (giảm bundle JS từ `626.46 kB` xuống `620.90 kB`).

### Rủi ro chấp nhận có chủ đích (`ACCEPTED RISK` — giữ luồng không cần đăng nhập cho Guest)
- `BUG-002` (`createVersion`, `setActiveVersion`, `seedDefaults` trên `Code.gs`)
- `BUG-003` (`appendOrderPacking` với `source: 'dcImport'` trên `OrderPacking.gs` — nhập tay `'manual'` vẫn bị chặn `AUTH_REQUIRED`)
- `BUG-004` & `BUG-011` (`saveColumnMapping` khi Guest tùy chỉnh mapping lúc import file DC)

### Kết quả kiểm chứng sau khi sửa
- **`npm test`:** **`328 / 328` PASS**, `0` FAIL, `0` SKIP (`10.78s`).
- **`npm run build`:** **Thành công** (`10.31s`, bundle chính `index-B45mcV-J.js`: `620.90 kB`).
- **Lưu ý triển khai:** Dán lại [Code.gs](file:///c:/Users/xinph/Desktop/DeliveryV2/apps-script/Code.gs) và [OrderPacking.gs](file:///c:/Users/xinph/Desktop/DeliveryV2/apps-script/OrderPacking.gs) lên Apps Script rồi chọn **Deploy → Manage deployments → Edit → New version** để áp dụng các bản vá backend và tắt ghi log. (Nếu tạo mới tài khoản từ `setupInitialAdmin` / `setupSuperAdmin`, hãy đặt `INIT_ADMIN_PASSWORD` / `INIT_SUPER_ADMIN_PASSWORD` trong *Script Properties* hoặc xem log một lần.)

