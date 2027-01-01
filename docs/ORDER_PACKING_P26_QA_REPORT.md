# Báo cáo Senior QA — Module Order Packing (3 Model P26: CGY4, PKK4, 4CS4)

- **Ngày thực hiện:** `2027-01-01`
- **Phạm vi:** Toàn bộ 3 file Shipment DC thực tế của dự án **P26** (`CGY4`, `PKK4`, `4CS4`), logic parse Excel, tính toán thùng/pallet, đồng bộ Google Sheets (`Plan ship` ↔ `Check sheet PK` ↔ `Master A1`), copy chế độ OP, phân quyền/JWT, tối ưu tốc độ Apps Script và toàn bộ unit test.
- **Kết quả tổng thể:** **180/180 unit test PASS** (`0 fail`, `6.49s`) · **Production build PASS** (`vite build`).

---

## 1. Kết quả kiểm thử 3 file Shipment DC thực tế (3.440 dòng · 3.550.197 pcs)

| Model | Tên file | Dung lượng | Thời gian parse | Sheet / Header | Số dòng (Raw → Parsed) | Tổng SL (Raw vs Parsed) | Khác biệt / Dị thường thực tế |
|---|---|---:|---:|---|---:|---:|---|
| **CGY4** | `CGY4_Shipments_20270105-07-08-09.xlsm` | 5.66 MB | **976 ms** | `Shipping plan` / R6 | `1.388 → 1.388` (mất 0) | `1.256.854` (**Diff = 0**) | Cột ma `A1:XEW1394` (trim còn `BM1394`), **31 dòng trống Country**, **90 dòng JP**, nhãn mix `7/12 CU+NCU, 7/19 CU` |
| **PKK4** | `VN_PKK4_Shipments_05-07-08-09Jan.xlsm` | 3.78 MB | **425 ms** | `Shipping plan` / R6 | `988 → 988` (mất 0) | `753.314` (**Diff = 0**) | Cột ngày đổi tên thành **`Pick up date`**, **4 dòng trống Forwarder**, **30 dòng JP**, cột **`SW` chứa mã barcode 20 số (`00684035391180321664`)**, **trùng `(SKU + DN)` có DN thật** |
| **4CS4** | `VN_4CS4_Shipments_202670105-08-09.xlsm` | 2.26 MB | **518 ms** | `Shipping plan` / R6 | `1.064 → 1.064` (mất 0) | `1.540.029` (**Diff = 0**) | Cột ma `A1:EE1070` (trim còn `BL1070`), **185 dòng JP**, thị trường **`HK2`**, nhãn **`NCU + CU`**, **trùng `(SKU + DN)` cùng SL** |

### Chỉ số chất lượng dữ liệu & công thức

| Hạng mục kiểm tra | CGY4 | PKK4 | 4CS4 | Tổng / Kết luận |
|---|---:|---:|---:|---|
| Dòng bị rớt khi parse | 0 | 0 | 0 | **0 / 3.440** |
| Lỗi `validateAndNormalizePlanRowInput` | 0 | 0 | 0 | **0 / 3.440** |
| SL không nguyên / âm / `NaN` | 0 | 0 | 0 | **0 / 3.440** |
| DN bị biến dạng khoa học (`e+`) | 0 | 0 | 0 | **0 / 3.440** |
| Nguy cơ formula injection (`=`, `+`, `-`, `@`) | 0 | 0 | 0 | **0 / 3.440** |
| Double-suffix `-JP-JP` trên dòng Nhật | 0 / 90 | 0 / 30 | 0 / 185 | **0 / 305** |
| Bảo toàn tổng SL chia pallet (`SUM(parts) === qty`) | 1.357 / 1.357 | 988 / 988 | 1.064 / 1.064 | **100.00% (3.409 / 3.409)** |
| Số thùng chẵn khớp cột công thức DC | 1.337 / 1.357 (98.5%) | 980 / 988 (99.2%) | 1.059 / 1.064 (99.5%) | Lệch ít dòng do DC tách tay thùng lẻ/IMEI/SW |

---

## 2. Lỗi nghiêm trọng phát hiện & đã xử lý

### `[CRITICAL]` Ghi đè/xóa nhầm dòng anh em trên `Check sheet PK` khi sửa dòng trùng `(SKU + DN)`

- **Dữ liệu thật gây lỗi:**
  - **PKK4:** `GA10868-US | DN 86760320` xuất hiện **3 dòng** (SL `174`, `8`, `10`); `GA11698-US | DN 86763733` xuất hiện **2 dòng** (SL `10`, `5`).
  - **4CS4:** `GA11581-US | DN 86764017` xuất hiện **2 dòng** cùng SL (`10`, `10`).
- **Nguyên nhân:** `updateOrderPackingRow` gọi `findPkRowIndicesForTarget` lấy toàn bộ các dòng có cùng `(SKU + DN)` trên `Check sheet PK`, rồi thay thế bằng kết quả chia pallet của **chỉ 1 dòng vừa sửa** → có thể làm mất số lượng các dòng anh em.
- **Giải pháp đã triển khai:**
  - [OrderPacking.gs](../apps-script/OrderPacking.gs): bổ sung `countPlanRowsBySkuDn()` và `pickUniquePkRowByQty()`.
  - [useOrderPackingStore.js](../src/hooks/useOrderPackingStore.js): hiển thị **Notification Warning** khi gặp case mơ hồ (`reason: 'AMBIGUOUS_DUPLICATE_SKU_DN'`).

```mermaid
flowchart TD
    A["Admin sửa dòng trên Plan ship"] --> B["Đếm số dòng Plan ship cùng (SKU + DN)"]
    B --> C{"Số dòng > 1?"}
    C -- "Không (bình thường)" --> D["Đồng bộ Check sheet PK tại chỗ / expand / shrink"]
    C -- "Có (trùng SKU + DN)" --> E["Tìm duy nhất 1 dòng PK khớp SL gốc"]
    E --> F{"Khớp đúng 1 dòng?"}
    F -- "Có (VD: PKK4 [174, 8, 10])" --> G["Chỉ cập nhật đúng dòng đó, giữ nguyên dòng anh em"]
    F -- "Không (VD: 4CS4 [10, 10])" --> H["Lưu Plan ship, bỏ qua sync PK & trả cảnh báo AMBIGUOUS_DUPLICATE_SKU_DN"]
```

---

## 3. So sánh cột `SW` và `Remark` giữa 3 Model P26

Cấu hình mặc định `DEFAULT_COLUMN_MAPPING.dcSource.remark = 'SW, REMARK, Note'` đang ưu tiên cột `SW`:

| Model | Cột `E ("SW")` | Cột `F ("Remark")` | Khuyến nghị |
|---|---|---|---|
| **CGY4** | Version SW (`CD1A.260618.001.A7` — 586 dòng) | `FRC1.1` (711 dòng) | Giữ mặc định hoặc đổi tùy nhu cầu |
| **PKK4** | **Barcode/SSCC 20 số (`00684035391180321664` — 908 dòng)** | `sub6` (622 dòng) | Nên vào **PKK4 → Làm từ file DC → Tùy chỉnh cột** đổi ô Remark thành **`Remark`** *(lưu riêng tại `_AppConfig` key `orderPackingColumnMapping:P26_PKK4`, không ảnh hưởng CGY4/4CS4)* |
| **4CS4** | `4CS4 - SW sub6`, `FRC2 mmwave`, `Old SW`, `New SW` (376 dòng) | Version SW (`CD1A.260618.001.A7` — 507 dòng) | Giữ mặc định hoặc đổi tùy nhu cầu |

### Dữ liệu khuyết nhẹ cần lưu ý khi lọc
- **CGY4:** 31 dòng trống `Destination country` (vẫn hiện đầy đủ khi chọn *Mọi thị trường*).
- **PKK4:** 4 dòng trống `Forwarder` (vẫn hiện đầy đủ khi chọn *Mọi Forwarder*).

---

## 4. Các cải tiến liên quan đã hoàn tất cùng đợt

1. **Tối ưu tốc độ Apps Script ([OrderPacking.gs](../apps-script/OrderPacking.gs)):**
   - Thêm `CacheService.getScriptCache()` (TTL 5 phút) cho metadata `_Models` & `_AppConfig` (xóa cache ngay khi ghi; **không** cache dữ liệu nghiệp vụ).
   - Memoize `SpreadsheetApp.openById()` theo từng request (`_openSsMemo`).
   - Gộp RPC `readA1RowSnapshot` (`13 getValue → 1 getValues`), `writeA1RowBatched` (`~17 RPC → 2–3 setValues`, bảo toàn công thức `Box/PL` & `Q'ty/pallet`), `updateOrderPackingRow` (`8 getValue + 8 setValue → 1 getValues + 3 setValues`).
   - Fix `migrateLegacyRegistryToCentralDb()` truyền `skipSeed = true` khi tạo tab `_Models` ở `SHIPPING[G]` để không ghi nhầm ID DB chung vào `P26_CGY4`.
2. **UX loading & switcher Order Packing:**
   - Thêm `TableLoadingSkeleton` (shimmer + `role="status"` + `op-panel-loading-bar`) thay màn hình *"Chưa có dữ liệu Plan ship"* + nút `Làm từ file DC` khi đang đồng bộ ([OrderPackingPage.jsx](../src/pages/OrderPackingPage.jsx)).
   - Thay 2 thẻ `<select>` mặc định ở header thành **pill switcher liền mạch** dùng custom `<Select>` có chấm màu model (`dot`), xóa badge `P26 · CGY4` bị trùng ([Select.jsx](../src/components/common/Select.jsx), [order-packing.css](../src/styles/order-packing.css)).

---

## 5. Danh sách Unit Test (`180/180 PASS`)

Chạy lại bất cứ lúc nào bằng lệnh: `npm test`

| File test | Nội dung bao phủ |
|---|---|
| [`tests/adminE2eCrud.test.mjs`](../tests/adminE2eCrud.test.mjs) | **Admin E2E bằng chữ ký JWT HS256 thật** qua `doPost`: chặn missing/expired/tampered/non-admin JWT trên cả 6 action; thêm tay `Plan ship` bỏ qua dòng whitespace & không có endpoint xóa Plan; sửa `Plan ship` + sync `PK` ở **đầu (expand 1→3) / giữa (shrink 2→1 + merge remark) / cuối (đổi ngày + xóa trắng remark + `ROW_CONFLICT` + `forceOverwrite`)**; CRUD `Master A1` **đầu / giữa / cuối** + đánh lại `TT`; `upsertModel` & `setModelStatus` (tạo, trùng key/ID, sửa, archive/restore) |
| [`tests/p26AllModelsQa.test.mjs`](../tests/p26AllModelsQa.test.mjs) | 3 file `.xlsm` thật của P26 (CGY4/PKK4/4CS4), switch mapping `PKK4` `SW → Remark`, bảo toàn chia pallet trên 3.409 dòng, nhãn `HK2` / `NCU + CU`, đảo/đổi tên cột + cột bẫy, thiếu cột bắt buộc, `-JP` lookup, màu copy PK, regression trùng `(SKU + DN)` trên PKK4 & 4CS4 |
| [`tests/orderPackingSpeedOpt.test.mjs`](../tests/orderPackingSpeedOpt.test.mjs) | RPC counting (`readA1RowSnapshot`, `upsertA1RowOnSheet`, `updateOrderPackingRow`), bảo toàn công thức, `CacheService` hit/miss/invalidation/fault-tolerance, `openById` memoization, regression migrate DB chung |
| [`tests/orderPackingFullQa.test.mjs`](../tests/orderPackingFullQa.test.mjs) | QA chi tiết file Shipment DC thực tế (ghost columns, aliases, decoy headers, mix labels) |
| [`tests/centralRegistryAndMapping.test.mjs`](../tests/centralRegistryAndMapping.test.mjs) | DB chung `REGISTRY_SPREADSHEET_ID`, kế thừa 4 tầng `_AppConfig`, migration idempotent |
| [`tests/multiModelRegistry.test.mjs`](../tests/multiModelRegistry.test.mjs) | Quản lý đa dự án / đa model (`P26`, `P27` × `CGY4`, `4CS4`, `PKK4`...) |
| [`tests/modelSwitchRaceCondition.test.mjs`](../tests/modelSwitchRaceCondition.test.mjs) | Ngăn dữ liệu cũ chớp nhầm khi chuyển model (`AbortController` + `seq`) |
| [`tests/modelSwitcherUi.test.mjs`](../tests/modelSwitcherUi.test.mjs) | Pill switcher custom `<Select>`, chấm màu `dot`, không còn `<select>` gốc |
| [`tests/tableLoadingState.test.mjs`](../tests/tableLoadingState.test.mjs) | Skeleton shimmer, dark mode `.dark`, `op-panel-loading-bar` |
| [`tests/a1Crud.test.mjs`](../tests/a1Crud.test.mjs) | Thêm / sửa / xóa SKU trên `Master A1` + phân quyền Admin |
| [`tests/planEditAndSync.test.mjs`](../tests/planEditAndSync.test.mjs) | Sửa dòng `Plan ship`, merge/xóa `Remark`, sync `Check sheet PK` đầu/giữa/cuối/rời rạc |
| [`tests/planRowValidation.test.mjs`](../tests/planRowValidation.test.mjs) | Validate nhập dòng `Plan ship`, trim khoảng trắng, chống ghi đè khi 3 người thêm đồng thời |
| [`tests/pkCopyMode.test.mjs`](../tests/pkCopyMode.test.mjs) | Chế độ Copy `Check sheet PK` giữ màu nhóm pallet từ cột `Ngày` trở đi |
| [`tests/pkEditValidation.test.mjs`](../tests/pkEditValidation.test.mjs) | Kiểm tra logic sửa SL / Remark trên `Check sheet PK` |
| [`tests/stickyColumns.test.mjs`](../tests/stickyColumns.test.mjs) | Stack Fixed Columns trên `Plan ship` & `Check sheet PK` |
| [`tests/dcColumnMappingAccess.test.mjs`](../tests/dcColumnMappingAccess.test.mjs) | User thường tùy chỉnh cột mapping DC, vẫn chặn sửa/xóa sheet khi chưa có Admin |
| [`tests/dcWorkerUpload.test.mjs`](../tests/dcWorkerUpload.test.mjs) | Parse Excel bằng Web Worker không đơ UI |
| [`tests/optimisticLockAndManualRefresh.test.mjs`](../tests/optimisticLockAndManualRefresh.test.mjs) | Optimistic locking (`ROW_CONFLICT`) & làm mới thủ công |
| [`tests/jwtAuth.test.mjs`](../tests/jwtAuth.test.mjs) | Đăng nhập JWT & phân quyền 10 phút |
| [`tests/fetchTimeout.test.mjs`](../tests/fetchTimeout.test.mjs) | Timeout request 60 giây (`AbortController`) |
| [`tests/confirmDialog.test.mjs`](../tests/confirmDialog.test.mjs) | Component `ConfirmDialog` dùng chung thay thế `window.confirm` |
| [`tests/notification.test.mjs`](../tests/notification.test.mjs) | Component `Notification` kiểu Ant Design + click-to-dismiss + phân loại type |

---

## 6. Checklist triển khai Production

- [ ] Dán bản mới của [OrderPacking.gs](../apps-script/OrderPacking.gs) lên project Standalone Apps Script → **Deploy → Manage deployments → Edit → New version → Deploy**.
- [ ] Kiểm tra URL trong `.env` **không chứa `/u/2/`** và `Who has access` là **`Anyone`**.
- [ ] Kiểm tra ô **`D2`** trong `SHIPPING[G] → _Models` đúng là ID của file **P26 CGY4 Order Packing** (`1z9rUPPxxTSP9QO-9Y2MjENIPhev0V0_WUIrj_RKe3vo`).
- [ ] *(Tùy chọn)* Vào model **PKK4 → Làm từ file DC → Tùy chỉnh cột** đổi trường Remark sang **`Remark`** nếu muốn lấy `sub6` thay vì mã barcode 20 số ở cột `SW`.
