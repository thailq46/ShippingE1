# Báo cáo Senior QA — Hệ thống Tạo Biên Bản Giao Hàng Tự Động

- **Ngày thực hiện:** `2027-01-02`
- **Vai trò:** Senior QA / Test Engineer
- **Dữ liệu kiểm thử thực tế (`trunk/`):**
  - `trunk/Truck.xlsx` — **cả 3 sheet** (`30.12`, `26.12`, `Trunk`) *(thực tế app luôn đọc sheet đầu tiên `30.12`)*
  - `trunk/CGY4 Shipments 20270105-07-08-09.xlsm` (`1,228` cặp DN/GPN · `1,181,026` pcs)
  - `trunk/VN 4CS4 Shipments 202670105-08-09.xlsm` (`1,028` cặp DN/GPN · `1,436,580` pcs)
  - `trunk/VN PKK4 Shipments 05-07-08-09Jan.xlsm` (`914` cặp DN/GPN · `715,094` pcs)
- **Phạm vi:** `truckInfoImporter.js`, `shipmentImporter.js`, `shipmentMatcher.js`, `DeliveryNotePaper.jsx`, `tripMetrics.js`, `format.js`, `templateBackup.js`, `excelExporter.js` (`getUniqueWorksheetName`). *(Loại trừ Order Packing theo yêu cầu.)*
- **Kết quả tổng thể:**
  - **Unit Test toàn repo:** **`222 / 222 PASS`** (`0 fail`, `0 skipped`, `8.86s`)
  - **Riêng test Tạo Biên Bản + Shipment Importer:** **`23 / 23 PASS`** (`deliveryNoteQa.test.mjs`: `10/10`, `shipmentImporter.test.mjs`: `13/13`)
  - **Production Build:** **`PASS`** (`vite build` trong `8.63s`, **0 warning**)

---

## 1. Kết quả kiểm thử dữ liệu thật trong `trunk/`

### 1.1. Cả 3 sheet của `trunk/Truck.xlsx`

| Sheet | Vai trò | Số INV | Số chuyến | Tổng Pallet (Calc / Expected) | Ngày đọc được | Giờ / Hãng | Ghép Shipment (`trunk/*.xlsm`) |
|---|---|---:|---:|---|---|---|---|
| **`30.12`** | **Sheet đầu tiên (production)** | `7` | `1` | **`7 / 7`** ✅ | **`30/12/2026`** *(đã fix lệch -1 ngày)* | `13:00` · `DSV` | **`7 / 7 INV (100%)`** |
| **`26.12`** | Test nhiều chuyến / merge (`22` merges) | `100` | `9` | **`158 / 158`** ✅ (9/9 chuyến khớp) | **`26/12/2026`** *(đã fix lệch -1 ngày)* | `09:00–14:00` · `DGF`, `Nippon Express`, `DSV` | *(khác ngày 26/12)* |
| **`Trunk`** | Test chuỗi `Truck info` gộp 1 dòng | `2` | `1` | **`4 / 4`** ✅ | **`29/12/2026`** *(đã fix lệch -1 ngày)* | `10:00` · `Nippon Express` | *(khác ngày 29/12)* |

### 1.2. Đối soát chi tiết sheet `30.12` × 3 file Shipment `.xlsm`

| STT | DN / Invoice | Model (`Loose CTNs`) | GPS | Ticket | PN (từ Shipment) | Qty (pcs) |
|---:|---|---|---:|---|---|---:|
| 1 | `86830065` | `PKK4` | `1` | `142847` | `GA12068-GB` | `130` |
| 2 | `86830066` | `PKK4` | — | `142847` | `GA12072-GB` | `130` |
| 3 | `86830040` | `4CS4` | `1` | `141840` | `GA10870-GB` | `220` |
| 4 | `86830042` | `4CS4` | — | `141840` | `GA11815-GB` | `80` |
| 5 | `86830020` | `CGY4` | `1` | `142812` | `GA12134-GB` | `340` |
| 6 | `86830021` | `CGY4` | — | `142812` | `GA12135-GB` | `540` |
| 7 | `86830023` | `CGY4` | — | `142812` | `GA12136-GB` | `170` |

- **Tổng theo Model ngày `30/12/2026`:** `4CS4 = 300 pcs` · `CGY4 = 1,050 pcs` · `PKK4 = 260 pcs` (Tổng **`1,610 pcs`**).

---

## 2. Các lỗi thực tế nghiêm trọng phát hiện & đã sửa

### `[CRITICAL]` 1. Lệch ngày `-1 ngày` khi đọc `Truck.xlsx` (`truckInfoImporter.js`)
- **Hiện tượng:** Serial Excel `46386` (ngày **`30/12/2026`**) bị đọc thành **`29/12/2026`** → `matched = 0/7 INV`! Tương tự sheet `26.12` bị thành `25/12/2026`, sheet `Trunk` bị thành `28/12/2026`.
- **Nguyên nhân:** `XLSX.read(..., { cellDates: true })` kết hợp `value.getDate()` (giờ local) gây lệch múi giờ và phụ thuộc `XLSX.SSF`.
- **Đã sửa:** Chuyển sang `cellDates: false` + hàm `excelSerialToUtcDate()` tính UTC thuần (xử lý chuẩn bug năm nhuận Lotus `serial === 60` và làm tròn phút để tránh `12:59:59`).

### `[CRITICAL]` 2. Vỡ parser `parseTruckDetails()` trên dữ liệu thật sheet `Trunk` & `30.12` (`truckInfoImporter.js`)
- **Sheet `30.12`:** `"Name: Trần Văn Thanh\nID No: 001085007935\nTEL: 0365884279\nBiển số xe: 29K- 05874"`
  - Trước: `plate="xe: 29K- 05874"`, `driver="Name: Trần Văn Thanh"`, `driverId="No: 001085007935"`
  - Sau: **`plate="29K- 05874"`, `driver="Trần Văn Thanh"`, `phone="0365884279"`, `driverId="001085007935"`** ✅
- **Sheet `Trunk`:** `"5T 52LD2313 Bùi Anh Dũng 0989 792 750 CMT:026081003634\n\nSeal: NXVN01229"`
  - Trước: `plate="52LD2313 Bùi Anh Dũng 0989 792 750 CMT:026081003634"`, `driver=""`, `phone=""`, `driverId="5T 52LD2313 ... :026081003634"`
  - Sau: **`plate="52LD2313"`, `driver="Bùi Anh Dũng"`, `phone="0989 792 750"`, `driverId="026081003634"`, `seal="NXVN01229"`** ✅
- **Bổ sung fix regex SĐT quốc tế `+84`** (`\b` không khớp trước dấu `+` → đổi sang `(?<!\d)\+84`).

### `[HIGH]` 3. Tối ưu & fix lỗi ẩn `shipmentImporter.js`
- Đọc chế độ nhẹ (`FAST_READ_OPTIONS`: bỏ style, HTML, formula, text, NF, VBA) + quét sparse 1 lượt đọc đúng 4 cột + `dateCache` + **lazy formula check** kèm **`sheetStubs: true`** (trước đây SheetJS ẩn ô công thức chưa có `<v>` nếu thiếu `sheetStubs`).
- Fix đếm nhầm dòng toàn khoảng trắng vào `skippedRows`.
- Tốc độ đọc cả 3 file `.xlsm` (`11.7 MB`, `3,440` dòng): **`~1.97s`**, không warning build.

### `[MEDIUM]` 4. Hardening duplicate React `key` trên bảng `DeliveryNotePaper.jsx`
- Đổi `key={column.key}` → `key={`${column.key}-${cIdx}`}` ở cả `<th>` và `<td>` trong `dn-grid-header` / `dn-grid-row` để ngăn React lệch node khi template tùy chỉnh có 2 cột trùng `key: 'custom'`.
- **Ghi chú về ảnh lỗi dòng 5 (`86830020`) trước đó:** kiểm chứng SSR trực tiếp trên **cả 6 layout** (`dsv`, `dgf`, `nippon`, `jusda`, `itl`, `dhl`) + `custom` trùng key đều render đúng số `<td>` trên mọi dòng (`DSV`: cả 7/7 dòng đều đúng `9` ô). Nếu vẫn tái hiện sau khi `F5`, cần kiểm tra DOM `<tr class="dn-grid-row">` dòng 5 trong DevTools hoặc extension trình duyệt.

---

## 3. Ma trận Unit Test đã viết (`tests/deliveryNoteQa.test.mjs` & `tests/shipmentImporter.test.mjs`)

| Module | Kịch bản kiểm thử (Cơ bản → Nâng cao) | Kết quả |
|---|---|---|
| `truckInfoImporter.js` | 3 sheet thật `Truck.xlsx` (`30.12`, `26.12`, `Trunk`), header lệch cột `D`, 22 merges, dòng ghi chú R103, đủ 6 hãng, giờ `AM/PM`, serial Excel, `truckNo` ghi đè biển số, `parseTruckDetails` đa dòng/1 dòng/`+84`/rỗng, lỗi hãng lạ/giờ sai/thiếu header/không có INV | **PASS** |
| `shipmentImporter.js` | Cờ đọc nhẹ, bỏ `sheet_to_json`, ưu tiên sheet (`Shipping plan` > chứa `shipping` > sheet đầu), ranh giới 50 dòng, alias, cột trùng chọn trái nhất, cột ma `!ref`, mọi định dạng ngày (`serial 1..61`, `ISO`, `DD/MM`, swap `MM/DD`, `Jan`), chặn `serial 60`, gộp `DN+Date+GPN` NFKC, lazy formula check (`ExcelJS`), 3 file `.xlsm` thật | **13 / 13 PASS** |
| `shipmentMatcher.js` | Khớp thật `7/7 INV` sheet `30.12`, multi-SKU 1 DN, cộng dồn nhiều file, xóa dữ liệu cũ khi unmatched, lọc đúng ngày trong `computeModelTotalsForTrip`, gom nhóm thiếu model | **PASS** |
| `DeliveryNotePaper.jsx` | SSR cả 6 layout chuẩn (`dsv`, `dgf`, `nippon`, `jusda`, `itl`, `dhl`), kiểm số lượng `<td>` = `layout.columns.length` trên từng dòng, multi-SKU, layout tùy chỉnh có 2 cột `key: 'custom'` trùng tên | **PASS** |
| `tripMetrics.js` & `format.js` | `parseNumeric`, chuyển đổi ngày input, `escapeHtml` chống XSS, `mixColor`, `hslToHex`, `getOperationCellStyleObject`, `computeDashboardStats` (tiến độ, chữ ký, bỏ qua trip blank) | **PASS** |
| `templateBackup.js` | Chặn thiếu file / JSON lỗi / thiếu `families` / thiếu `familyId` / `name`, loại `rawFile`, merge nâng `latestVersion` | **PASS** |
| `excelExporter.js` | `getUniqueWorksheetName`: lọc ký tự cấm `\ / ? * [ ] :`, cắt 31 ký tự, tự đánh `(2)`, `(3)` không phân biệt hoa/thường | **PASS** |

---

## 4. Khuyến nghị tiếp theo
- Sau khi `F5` tải lại `/delivery`, upload lại `trunk/Truck.xlsx` và 3 file `.xlsm` để kiểm tra hiển thị trực tiếp thông tin lái xe mới (`29K- 05874`, `Trần Văn Thanh`, `001085007935`) và dòng 5 (`86830020`).
- Có thể mở rộng thêm test cho `templateExcelParser.js` (import mẫu `.xlsx`) và luồng export ExcelJS end-to-end khi bổ sung template mẫu `.xlsx` vào `trunk/`.
