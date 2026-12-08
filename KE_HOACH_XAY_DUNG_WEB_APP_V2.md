# Bản Kế hoạch Kiến trúc & Nghiệp vụ Chính thức (v2.3 — Hoàn thành Bước 2.5 & Chuẩn bị Bước 3)
## Nền tảng Rà soát & Tổng hợp Báo cáo Đa Module — QLTDAKLAK Platform

> **Trạng thái (08/12/2026):** Đã **hoàn thành 100% Bước 1, Bước 2 và Bước 2.5** (5/5 bộ Vitest — 28/28 test đạt, build production thành công). Toàn bộ 10 mẫu file thực tế (6 mục toàn hệ thống & 4 nguồn cấp đơn vị) đã hoàn chỉnh kiểm tra lỗi, xem trước, gom nhóm, xuất cảnh báo & đối chiếu 2 mã đơn vị cũ/mới. Sẵn sàng bước vào **Bước 3 (Supabase + GitHub Pages + Cron giữ thức DB)**.

---

## 1. Kiến trúc Tổng thể Đa Module & Nguyên tắc Không Phụ thuộc (Zero Lock-in)

Hệ thống được xây dựng theo mô hình **Modular Monolith** gồm **Nền tảng Lõi (`src/core`)** dùng chung cho toàn bộ kế hoạch dài hạn và **Các Module Nghiệp vụ Độc lập (`src/modules/*`)** cắm vào qua `ModuleRegistry`.

- **Bước 1–2 (Chạy thử Local):** Hoạt động hoàn chỉnh trên trình duyệt với IndexedDB (`local-idb.ts`), giả lập đầy đủ 3 vai trò (`Admin / Lãnh đạo / Chuyên quản`), công thức chính xác `Decimal` + `Vitest`, xuất 5 báo cáo Excel `.xlsx` chuẩn mẫu in.
- **Bước 3 (Triển khai chính thức):** Kết nối **`SupabaseAdapter`** (PostgreSQL + Auth + RLS) + **GitHub Pages** qua biến cấu hình — **không phải sửa mã nguồn nghiệp vụ**. Trong tương lai nếu chuyển sang VPS Việt Nam hoặc máy chủ nội bộ cơ quan, chỉ cần thay lớp `DataAdapter`.

```mermaid
flowchart TD
    subgraph UI["Giao diện Web (Local Dev / GitHub Pages)"]
        Shell["Core Shell (Đăng nhập username, Menu đa module, Chọn năm báo cáo, ConfirmDialog)"]
        M1["Module 1: Tách số thu HSSV (HSSV, CSSKBĐ, Thù lao, D11a-TS, C12-TS)"]
        M2["Module 2..N: Rà soát dữ liệu triệu dòng & Báo cáo khác (Tương lai)"]
        Shell --> M1
        Shell --> M2
    end

    subgraph Core["Nền tảng Lõi (src/core)"]
        Engine["Pure Calculation Engine (Decimal + Chỉ số tháng [S, E])"]
        DuckDB["Local Analytics Engine (DuckDB-Wasm + Web Worker + OPFS: 1-3M dòng)"]
        ExcelIO["Excel Import/Export Engine (ExcelJS chuẩn biểu mẫu in)"]
        Adapter["DataAdapter Interface (Local IndexedDB <-> Supabase)"]
    end

    subgraph Storage["Tầng Lưu trữ Lai"]
        LocalDB["Máy Local (File thô 1-3M dòng / PII, Chế độ Local Bước 1-2)"]
        Supa["Supabase PostgreSQL + Auth + RLS (Danh mục lõi, Dữ liệu cộng tác, Kết quả lỗi/tổng hợp)"]
        Backup["Backup Định kỳ (Xuất JSON/Excel lưu OneDrive cơ quan)"]
    end

    M1 --> Engine
    M1 --> ExcelIO
    M1 --> Adapter
    M2 --> DuckDB
    DuckDB <--> LocalDB
    M2 -- "Chỉ đồng bộ lỗi & tổng hợp" --> Adapter
    Adapter <--> LocalDB
    Adapter <--> Supa
    Supa -. "Admin tải sao lưu" .-> Backup
```

---

## 2. Đặc tả Logic Tính toán & Tham số Động — Module 1 (Tách số thu HSSV)

### 2.1. Thuật toán cốt lõi: Chỉ số tháng tuyệt đối `[S, E]` & Quy ước Năm báo cáo (`Y1`, `Y2`)
Thay thế toàn bộ các hàm `MIN/MAX/IF/SUMPRODUCT` trên Excel bằng phép quy đổi mọi cặp `(Năm, Tháng)` sang **1 số nguyên duy nhất**:

$$\text{idx}(y, m) = y \times 12 + (m - 1)$$

Mỗi dòng phát sinh (từ **cả `SL_NAMTRUOC` lẫn kỳ năm nay**) là một đoạn số nguyên đóng $[S, E] = [\text{idx}(\text{tu\_nam}, \text{tu\_thang}),\; \text{idx}(\text{den\_nam}, \text{den\_thang})]$:
- **Tổng số tháng HSD:** $V_{\text{raw}} = E - S + 1$ *(chặn lỗi nhập liệu nếu $E < S$)*.
- **Số tháng rơi vào năm dương lịch $Y$:**
  $$\text{monthsInYear}(Y) = \max\big(0,\; \min(E, \text{idx}(Y, 12)) - \max(S, \text{idx}(Y, 1)) + 1\big)$$
- **Bất biến kiểm chứng:** $\text{months}(<Y_1) + \text{months}(Y_1) + \text{months}(Y_2) + \text{months}(>Y_2) \equiv E - S + 1$.
- **Thống nhất cách gọi Năm báo cáo:** gọi theo năm hiện tại **`Y1`** (tương ứng năm học $Y_1\text{–}Y_2$, không hiển thị dạng "Kỳ $Y_1\text{–}Y_2$").
- **Quản lý danh sách năm báo cáo (`HssvParamsPage`):**
  - Cho phép **Thêm / Sửa / Xóa** năm báo cáo; cấu hình nguồn dữ liệu năm trước (`Tự động lấy từ năm học trước` hoặc `Import danh sách năm trước`).
  - Việc upload file Excel `SL năm trước` **không thực hiện tại Tham số** mà thực hiện thống nhất tại menu **Import & Sao lưu → tab `2. SL năm trước`**.
  - Khi **Sửa**: chỉ cho phép sửa năm $Y_1$ và thay đổi nguồn dữ liệu năm trước.
  - Khi **Xóa**: chỉ được phép xóa khi đã xóa sạch toàn bộ dữ liệu của tất cả mã đơn vị thuộc năm đó (chỉ cần còn 1 đơn vị có dữ liệu là chặn xóa).
- **Quy tắc gộp 2 cột năm khi lên báo cáo:** phần ứng với HSD **$\le Y_1$** gộp vào cột năm $Y_1$; phần ứng với HSD **$\ge Y_2$** gộp vào cột năm $Y_2$ kèm cảnh báo nếu có dữ liệu `< Y1` hoặc `> Y2`. Dữ liệu $Y_2$ và $> Y_2$ được tự động kết chuyển sang `SL_NAMTRUOC` cho năm sau.

---

### 2.2. Hệ thống Tham số Dùng chung (Cấu hình động bởi Admin)
Tất cả các danh mục dưới đây **dùng chung cho tất cả các năm báo cáo**, mọi danh mục đều có **Thêm / Sửa / Lưu / Xóa (kèm hộp thoại xác nhận `ConfirmDialog`)**:

1. **Danh mục Mức đóng (chỉ tách Đối tượng đóng & NSNN hỗ trợ — bỏ tách TW/ĐP):**
   - Đơn giá tổng $100\%$: $\text{ĐG}_{\text{tổng}} = \text{ROUND}(\text{Lương CS} \times \text{Tỷ lệ BHYT},\; 0)$.
   - Đơn giá đối tượng đóng: $\text{ĐG}_{\text{ĐT}} = \text{ROUND}(\text{ĐG}_{\text{tổng}} \times \text{Tỷ lệ ĐT},\; 0)$.
   - **2 tùy chọn làm tròn phần NSNN hỗ trợ:**
     - **Làm tròn theo `D03a-TS`:** $\text{ĐG}_{\text{NS}} = \text{ĐG}_{\text{tổng}} - \text{ĐG}_{\text{ĐT}}$ (số tròn). Trên bảng chi tiết đơn vị, số tiền NSNN nhân trực tiếp theo đơn giá này → **từng dòng, từng đợt và số tổng đơn vị luôn là số tròn**.
     - **Làm tròn theo `B02a-TS`:** $\text{ĐG}_{\text{NS}}$ chia ngược tỷ lệ với $\text{ĐG}_{\text{ĐT}}$ ($\text{ĐG}_{\text{NS}} = \text{ĐG}_{\text{ĐT}} \div \text{Tỷ lệ ĐT} \times \text{Tỷ lệ NS}$). Trên bảng chi tiết, **số tiền NSNN từng dòng/đợt không làm tròn** (hiển thị 0 chữ số thập phân ở bảng phát sinh), **chỉ làm tròn ở số tổng cấp đơn vị**.
   - Các ô nhập Lương cơ sở và Tỷ lệ % hiển thị đúng quy tắc dấu ngăn cách hàng nghìn / dấu thập phân ngược nhau (`1.000.000` và `4,5`, hoặc ngược lại theo cấu hình hệ thống).

2. **Danh mục Loại UNC (`core_unc_types`):**
   - Admin thêm, sửa, xóa các loại UNC và tick chọn cờ **`Là thoái thu`** để engine tự động tách giữa: *Số tiền thực thu*, *Số tiền thoái thu*, và *Số thu sau khi trừ thoái thu*.

3. **Danh mục Loại phát sinh (`core_phat_sinh_types`):**
   - Admin thêm, sửa, xóa từng loại phát sinh và cấu hình trực tiếp 3 thuộc tính điều khiển logic: **`Là giảm hoàn trả`**, **`Có tính thù lao`**, **`Có trích CSSKBĐ`**.

4. **Danh mục Tỷ lệ thù lao theo Nhóm Quy định (`core_cau_hinh_thulao`):**
   - Quản lý theo từng **Nhóm quy định**, hiệu lực dạng **`MM/YYYY` – `MM/YYYY` (hoặc Hiện tại)**; từng dòng phát sinh căn cứ `thangPs/namPs` để khớp đúng quy định hiệu lực.
   - Mỗi nhóm quy định cho phép cấu hình nhiều **Phương thức đóng** (khoảng số tháng `Từ tháng – Đến tháng`), **Tỷ lệ thù lao (%)**, cờ **`Thu hồi thù lao đối với phát sinh giảm hoàn trả`**, và **`Ngưỡng làm tròn D11/thẻ`** riêng cho từng phương thức đóng.
   - Đã cài sẵn chuẩn 2 quy định:
     - **Quyết định 2222/QĐ-BHXH** (`10/2022` → `09/2026`, **không** thu hồi thù lao với giảm hoàn trả): 1–5 tháng `2,10%`; 6–11 tháng `2,52%`; từ 12 tháng trở lên `2,80%`.
     - **Quyết định 726/QĐ-BHXH** (`10/2026` → `Hiện tại`, **có** thu hồi thù lao với giảm hoàn trả): từ 1 tháng trở lên `2,60%`.

5. **Danh mục Lý do (5 nhóm cấu hình động):**
   - `Điều chỉnh theo đợt`, `Điều chỉnh số tổng`, `Không chi thù lao`, `Chênh lệch D11a-TS`, `Chênh lệch đợt thu`.
   - Mỗi lý do có cờ **`Bắt buộc nhập chi tiết lý do`** (ví dụ lý do *"Khác"*).

---

### 2.3. Nghiệp vụ Nhập liệu Chi tiết Đơn vị, Thù lao & Đối chiếu `D11a-TS` (`UnitDetailPage.tsx` & `UnitImportTab.tsx`)
1. **Thanh tiêu đề đơn vị, Tháng kiểm tra chung & Khu vực Tổng hợp:**
   - Tiêu đề hiển thị song song **Mã ĐV cũ / Mã ĐV mới** và Tên đơn vị để chuyên quản dễ tra cứu; đặt bộ chọn **`Tháng kiểm tra`** (`Tháng 1..12/Y1`) dùng chung trên đầu trang cho cả bảng tổng hợp và đối chiếu C12-TS.
   - **Khóa nút `Gửi duyệt` của Chuyên quản:** chỉ cho phép gửi duyệt chốt khóa khi đạt đủ **4 điều kiện**: (1) `Tháng kiểm tra = Tháng 12/Y1`; (2) `Tổng tiền UNC − Tổng phát sinh = 0`; (3) Đối chiếu `C12-TS` đạt yêu cầu; (4) Toàn bộ các đợt chênh lệch `D11a-TS` đã chọn nguyên nhân và nhập đủ thuyết minh chi tiết (hiển thị thanh nhắc điều kiện còn thiếu ngay dưới tiêu đề).
   - **Khu vực Số liệu tổng hợp đơn vị (2 dòng 9 mục + Dòng 3 đối chiếu toàn đơn vị):**
     - *Dòng 1 (Mục 1–5):* Số thẻ ($Y_1$ / $Y_2$), Số tiền thực thu, Số tiền thoái thu, Số thu sau trừ thoái thu, Số tiền NSNN hỗ trợ.
     - *Dòng 2 (Mục 6–9):* Số liệu chi CSSKBĐ, Số liệu chi thù lao, Chênh lệch D11a-TS, Chênh lệch C12-TS theo `Tháng kiểm tra`.
     - *Dòng 3 (Tổng hợp đối chiếu toàn đơn vị):* Hiển thị **`Tổng tiền UNC`**, **`Tổng phát sinh Y1`**, **`Tổng phát sinh Y2`** và **`Chênh lệch`** toàn đơn vị (tự động cộng thêm **Điều chỉnh số tổng** nếu có).
   - Thanh **5 tab** (`Import dữ liệu`, `Đợt phát sinh - thu tiền`, `CSSKBĐ`, `Đối chiếu 2 chiều D11a-TS`, `Đối chiếu C12-TS`) được tô màu nền phân tách rõ ràng; đặt **`Import dữ liệu`** ở vị trí đầu tiên.

2. **Tab 0 — Import dữ liệu cấp đơn vị (tách 2 phân hệ độc lập):**
   - Kiểm tra mã đơn vị chấp nhận khớp **Mã ĐV mới hoặc Mã ĐV cũ** của đơn vị đang mở; lưu đệm 3 nguồn thô hàng ngàn dòng trên **IndexedDB cục bộ trình duyệt (`0 MB` Cloud)** kèm nút xóa theo từng nguồn và hướng dẫn thao tác xuất từ TST.
   - **Phân hệ 1 — Import Chứng từ UNC (`7. UNC.xlsx`):** kiểm tra `Số UNC` text, `Ngày UNC` (`dd/mm/yyyy`), 3 loại (`Thu > 0`, `Thoái thu < 0`, `Trả thừa < 0`); đối chiếu trùng toàn bộ 4 trường với mọi UNC hiện có; cho phép thêm từng dòng hoặc thêm tất cả vào đợt đặc biệt **`UNC chưa gắn phát sinh`**.
   - **Phân hệ 2 — Import Dữ liệu Phát sinh (`8. PS tăng giảm`, `9. DSTG T12`, `10. D03a-TS` chọn nhiều file cùng lúc):**
     - Bổ sung `Mức lương cũ` từ `8. PS tăng giảm` cho các dòng giảm (`TYPE = G`) trên `D03a-TS` (cùng tháng ghép theo thứ tự `Ngày PS` tăng dần với `MA_QT` tăng dần); **bỏ qua** các dòng tăng/giảm có mức lương $\le 0$ hoặc trống.
     - **Phân biệt `DEN_THANG` trên D03a-TS và `Đến tháng` Bảng đối chiếu:** `DEN_THANG` trên D03a-TS chỉ dùng so sánh với `Tháng PS` trên `MA_QT` (`< Tháng PS` → đưa vào danh sách cảnh báo *Phát sinh bổ sung tăng/giảm*); `Đến tháng` trên Bảng đối chiếu của *Tăng cấp thẻ* là tháng hết HSD (`TU_THANG + SO_THANG − 1`).
     - Rà soát *Phát sinh giảm* theo lịch sử HSD từ `9. DSTG T12` (`tuThang + soThang − 1`, bỏ qua `hanTheTu`/`hanTheDen`) và phát sinh tăng trước đó: `TU_THANG = HSD + 1` → giảm kịp thời (bỏ qua); `> HSD + 1` → cảnh báo *Giảm chưa kịp thời*; `< HSD + 1` → **Giảm hoàn trả** (kế thừa `TY_LE_NSNN` từ lần tăng trước, `Từ tháng = TU_THANG`, `Đến tháng = HSD`, gán **Số lượng âm**); không có lịch sử → cảnh báo riêng. Toàn bộ 4 nhóm cảnh báo đều cho phép **Xuất Excel**.
     - Gom nhóm theo `(MA_QT, Loại PS, Mức đóng, Từ tháng, Đến tháng)`, cho chỉnh lại Mức đóng nếu đơn giá chưa có trong danh mục, đối chiếu trùng sau gom nhóm với `SL năm trước` & Bảng đối chiếu; khi thêm sẽ gom cùng đợt nếu cùng `(MA_QT, Loại PS)` và tách thành 2 đợt riêng nếu khác loại PS.

3. **Tab 1 — Đợt phát sinh - thu tiền:**
   - **Chế độ chỉnh sửa an toàn:** cả dòng phát sinh và chứng từ UNC đều **chỉ đọc mặc định**, chỉ mở nhập liệu theo state nháp khi bấm **Sửa** và kiểm tra hợp lệ khi bấm **Lưu / Hủy** (tránh lỗi xóa trắng ô khi đang nhập).
   - **Đợt chuyển tiếp `SL_NAMTRUOC`:** mặc định **thu gọn** ở đầu trang.
   - **Mỗi Đợt thu:** tiêu đề thống kê số thẻ theo từng loại HSD (vd: `1 thẻ 12 tháng, 1 thẻ 11 tháng`); viền **xanh lá / đỏ**; đưa đợt lên/xuống; chọn lý do chênh lệch đợt; chuyển từng UNC hoặc dòng PS sang đợt khác; merge cell tiêu đề *Tiền ĐT / NSNN*; cột `CSSKBĐ` từng dòng; tick *Không chi thù lao* + lý do; **Điều chỉnh 2 cấp** (theo đợt & số tổng).

4. **Tab 2 — CSSKBĐ & Tab 3 — Đối chiếu 2 chiều `D11a-TS`:**
   - Các bảng xem trước (`Mẫu tổng hợp CSSKBĐ`, `Mẫu tổng hợp Thù lao`) và 5 báo cáo đầu ra **chỉ dùng Mã đơn vị mới** kèm cột **Tên đơn vị**.
   - Bảng đối chiếu `D11a-TS` dạng phẳng, sắp xếp theo trạng thái (`Lệch vượt ngưỡng` → `Chỉ có trên PS` → `Chỉ có trên D11a-TS` → `Trong ngưỡng` → `Khớp 100%`), không tự gán lý do mặc định cho `only_on_ps` để bắt buộc chuyên quản chọn đúng nguyên nhân trước khi gửi duyệt.

5. **Chuẩn hóa hiển thị số tiền & xác nhận xóa:** bỏ ký tự `"đ"`; NSNN trên dòng PS hiển thị 0 chữ số thập phân; mọi nút Xóa đều có `ConfirmDialog`.

---

### 2.4. Trung tâm Import Hàng loạt & Danh mục Đơn vị (`ImportBackupPage.tsx` & `MasterDataPage.tsx`)
Đã **bỏ hẳn** mục Import file mẫu cũ (`Tach so thu HSSV.xlsx`), chuẩn hóa cấu trúc cột theo 6 file mẫu thực tế trong `Mau Import` — toàn bộ đều tích hợp **kiểm tra lỗi + modal xem trước (`ImportPreviewModal`)**, ánh xạ theo **Mã đơn vị mới**, và hỗ trợ **sửa trực tiếp theo dòng**:

| Mục / Tab | Phạm vi áp dụng | Cấu trúc mẫu & Chức năng đã hoàn thiện |
|---|---|---|
| **1. Danh mục đơn vị (`MasterDataPage`)** | **Dùng chung mọi kỳ** | Mẫu `1. Danh muc don vi.xlsx` (4 cột: `Mã ĐV cũ`, `Mã ĐV mới`, `Tên đơn vị`, `User chuyên quản`). Hiển thị song song 2 mã tại danh mục, bảng đơn vị & tab import; cho phép bấm **Sửa / Lưu / Hủy** từng dòng và tự động đồng bộ sang mọi kỳ báo cáo. |
| **2. SL năm trước** | **Theo năm (`Y1`)** | Mẫu `2. SL nam truoc.xlsx` (11 cột: `Mã ĐV mới`, `Năm PS`, `Tháng PS`, `Đợt PS`, `Loại PS`, `Mức đóng`, `Số lượng`, `Từ-Đến`). Khóa import khi kỳ chọn `Tự động kết chuyển`. |
| **3. Đối chiếu D11a-TS** | **Theo năm (`Y1`)** | Mẫu `3. D11.xlsx` (3 cột: `Mã ĐV mới`, `Mã đợt PS`, `Thù lao`). Xem, thêm, sửa trực tiếp và xóa dòng. |
| **4. Số dư C12-TS** | **Theo năm (`Y1`)** | Mẫu `4. C12.xlsx` (5 cột: `Mã ĐV mới`, `Tháng`, `Năm`, `Số thẻ`, `Tiền cuối kỳ`). **Tự động đổi dấu `Tiền cuối kỳ`** (âm = thừa tiền, dương = thiếu tiền) trước khi lưu và đối chiếu với số tiền còn lại trên C12-TS. |
| **5. Đã trích CSSKBĐ** | **Theo năm (`Y1`)** | Mẫu `5. CSSKBD.xlsx` (2 cột: `Mã ĐV mới`, `Đã trích CSSKBĐ`). Xem, kiểm tra trùng/số âm & sửa trực tiếp. |
| **6. Đã chi Thù lao** | **Theo năm (`Y1`)** | Mẫu `6. Thu lao.xlsx` (2 cột: `Mã ĐV mới`, `Đã chi thù lao`). Xem, kiểm tra trùng/số âm & sửa trực tiếp. |

---

### 2.5. Logic Tính CSSKBĐ & Đối chiếu `C12-TS` theo `Tháng KT` (`1..12`)
- **CSSKBĐ:** chỉ tính phần số thu + NSNN ứng với các tháng HSD nằm trong đúng năm $Y_1$ và được tích đủ ĐK; tính theo tỷ lệ `tyLeCsskbd` (`5%`), làm tròn `ROUNDDOWN` ở số tổng cấp đơn vị.
- **Đối chiếu `C12-TS` tại `Tháng KT` ($T_{KT} = \text{idx}(Y_1, m_{KT})$):**
  - Lấy toàn bộ dòng phát sinh (`SL_NAMTRUOC` + năm nay) có thời điểm PS $\le T_{KT}$ **HOẶC** thuộc cụm có UNC nộp tại tháng $\le T_{KT}$.
  - Số thẻ còn HSD: cộng $I$ nếu $S \le T_{KT} \le E$; Tiền còn lại sau $T_{KT}$: $\max(0, E - \max(S, T_{KT}+1) + 1) \times H \times I$.
  - Đối chiếu trực tiếp cả **Số thẻ** và **Số tiền** với C12-TS đã import; mục tiêu `Chênh lệch = 0` → Đạt yêu cầu.

---

## 3. Tổ chức Dữ liệu Lai (Local vs. Supabase), Phân quyền, Quy trình & Báo cáo

| Hạng mục | Phương án đã chốt |
|---|---|
| **Lưu trữ & Xử lý Lai (PA 5.1A)** | - **IndexedDB cục bộ trình duyệt (đã triển khai cho dữ liệu đệm Import đơn vị):** Lưu trữ an toàn dữ liệu gốc hàng ngàn dòng (`D03a-TS`, `PS tăng giảm`, `DSTG T12`) ngay trên máy người dùng (`0 MB` lên Cloud, không phình JSON backup).<br>- **Local Analytics Engine (`DuckDB-Wasm + Web Worker + OPFS` — Bước 3):** Mở rộng cho bài toán **1–3 triệu dòng** của các module rà soát tương lai và dữ liệu PII.<br>- **Supabase (PostgreSQL + Auth + RLS — Bước 3):** Lưu danh mục lõi, dữ liệu cộng tác Module 1 (dữ liệu đã gom nhóm & đối chiếu) và kết quả lỗi/tổng hợp từ các module triệu dòng. Kèm nút **Backup JSON / Khôi phục JSON**. |
| **Tài khoản & Phân quyền (PA 5.2B)** | - **Admin:** Toàn quyền (tạo, khóa/mở khóa, reset MK, **xóa tài khoản (trừ Admin)**, **đổi vai trò tài khoản**, danh mục đơn vị cũ/mới & tham số module, phân công chuyên quản, import & sửa thủ công, khóa/mở khóa kỳ/đơn vị, backup/reset).<br>- **Lãnh đạo:** Xem toàn bộ đơn vị, dashboard lệch, nhật ký & 5 báo cáo — **không chỉnh sửa**.<br>- **Chuyên quản:** Chỉ được **sửa** các đơn vị phụ trách khi ở trạng thái `draft`; được **xem (chỉ đọc)** đơn vị khác & báo cáo tổng hợp. |
| **Quy trình chốt khóa (PA 5.3A)** | **3 trạng thái:** `Đang rà soát (draft)` $\longrightarrow$ Chuyên quản `Gửi duyệt (submitted)` *(bắt buộc thỏa mãn 4 điều kiện: Tháng KT = 12/Y1, Tổng UNC = Tổng PS, C12 đạt yêu cầu, D11 đã giải trình đủ)* $\longrightarrow$ Admin `Chốt khóa (locked)` *(Admin có thể mở khóa và ghi `audit_log`)*. |
| **5 Báo cáo đầu ra Module 1 (Web + Xuất `.xlsx` chuẩn in — Dùng Mã ĐV mới + Tên ĐV)** | 1. **`BANGTACH`** — Bảng tách số thu HSSV<br>2. **`CSSKBD`** — Bảng tổng hợp trích chuyển kinh phí CSSKBĐ<br>3. **`THULAO`** — Bảng tổng hợp chi thù lao<br>4. **`D11a-TS`** — Báo cáo đối chiếu 2 chiều thù lao & thuyết minh chênh lệch<br>5. **`C12-TS`** — Báo cáo tổng hợp đối chiếu số dư C12-TS theo Tháng KT |

---

## 4. Thiết kế Cơ sở Dữ liệu & Cấu trúc Thư mục Đa Module

```mermaid
erDiagram
    core_profiles {
        uuid id PK
        text username UK
        text full_name
        text role "admin | leader | specialist"
        boolean is_active
    }
    core_ky_bao_cao {
        uuid id PK
        text ma_ky UK "2025-2026"
        int nam_hien_tai "2025"
        int nam_sau "2026"
        text sl_nam_truoc_mode "carry_forward | import"
        uuid source_ky_id
        text trang_thai "open | locked | archived"
    }
    core_don_vi {
        text ma_don_vi PK
        text ten_don_vi
        text trang_thai "active | merged | dissolved"
        text ghi_chu
    }
    core_phan_cong {
        uuid id PK
        uuid ky_id FK
        text ma_don_vi FK
        uuid chuyen_quan_id FK
    }
    core_muc_dong {
        uuid id PK
        text ma_muc
        text ten_muc
        numeric luong_co_so
        numeric ty_le_bhyt
        numeric ty_le_dt
        numeric ty_le_ns
        text nsnn_rounding_mode "D03a-TS | B02a-TS"
        bigint don_gia_dt
        numeric don_gia_ns
        bigint don_gia_tong
    }
    core_cau_hinh_thulao {
        uuid id PK
        text group_id
        text ten_quy_dinh
        text hieu_luc_tu "YYYY-MM"
        text hieu_luc_den "YYYY-MM | null"
        int tu_thang
        int den_thang
        numeric ty_le
        boolean khau_tru_giam_hoan_tra
        int nguong_lech_d11_moi_the
    }
    core_unc_types {
        uuid id PK
        text ten_loai
        boolean is_thoai_thu
    }
    core_phat_sinh_types {
        uuid id PK
        text ten_loai
        boolean is_giam_hoan_tra
        boolean tinh_thu_lao
        boolean trich_csskbd
    }
    core_reason_configs {
        uuid id PK
        text category
        text label
        boolean require_detail
    }
    hssv_don_vi_ky {
        uuid id PK
        uuid ky_id FK
        text ma_don_vi FK
        boolean[] csskbd_thang
        numeric ty_le_csskbd
        bigint csskbd_da_chi
        bigint thulao_da_chi
        jsonb override_tong_detail
        text trang_thai "draft | submitted | locked"
    }
    hssv_cum_doi_chieu {
        uuid id PK
        uuid don_vi_ky_id FK
        int stt
        boolean is_override
        jsonb override_detail
        text chenh_lech_reason
        text chenh_lech_detail
    }
    hssv_unc {
        uuid id PK
        uuid cum_id FK
        text so_unc "text giu so 0 dau"
        bigint so_tien_unc
        date ngay_unc
        text loai_unc
    }
    hssv_phat_sinh {
        uuid id PK
        uuid cum_id FK
        uuid ky_id FK
        text ma_don_vi FK
        text nguon "NAM_NAY | NAM_TRUOC"
        int thang_ps
        int nam_ps
        int dot_ps
        text loai_ps
        uuid muc_dong_id FK
        int so_luong
        int tu_thang
        int tu_nam
        int den_thang
        int den_nam
        boolean khong_chi_thulao
        text ly_do_khong_chi
        text chi_tiet_khong_chi
    }
    hssv_d11 {
        uuid id PK
        uuid ky_id FK
        text ma_don_vi FK
        text dot_goc
        int nam_ps
        int thang_ps
        int dot_ps
        bigint thulao_d11
        boolean chi_theo_d11
        text nguyen_nhan_lech
        text thuyet_minh
    }
    hssv_c12_import {
        uuid id PK
        uuid ky_id FK
        text ma_don_vi FK
        int thang_kt
        int so_the_c12
        bigint so_du_cuoi_ky
    }

    core_ky_bao_cao ||--o{ core_phan_cong : "kỳ"
    core_don_vi ||--o{ core_phan_cong : "đơn vị"
    core_profiles ||--o{ core_phan_cong : "phụ trách"
    core_ky_bao_cao ||--o{ hssv_don_vi_ky : "năm báo cáo"
    core_don_vi ||--o{ hssv_don_vi_ky : "đơn vị"
    hssv_don_vi_ky ||--o{ hssv_cum_doi_chieu : "đợt thu"
    hssv_cum_doi_chieu ||--o{ hssv_unc : "chứng từ UNC"
    hssv_cum_doi_chieu ||--o{ hssv_phat_sinh : "dòng phát sinh"
    core_muc_dong ||--o{ hssv_phat_sinh : "áp dụng"
    core_ky_bao_cao ||--o{ hssv_d11 : "đối chiếu D11"
    core_ky_bao_cao ||--o{ hssv_c12_import : "đối chiếu C12"
```

### Cấu trúc thư mục dự án (Modular Monolith)
```text
BC HSSV/
├── .github/workflows/ci-deploy.yml     # Vitest + Build + Deploy GitHub Pages
├── supabase/migrations/                # 001_core.sql, 002_mod_hssv.sql, 003_rls.sql
├── src/
│   ├── core/
│   │   ├── auth/                       # Đăng nhập username + đổi mật khẩu + RBAC 3 vai trò
│   │   ├── db/                         # DataAdapter (local-idb.ts & supabase-adapter.ts)
│   │   ├── local-engine/               # DuckDB-Wasm + Web Worker + OPFS (Bước 3)
│   │   ├── math/                       # Decimal exact + Month-Index [S, E]
│   │   ├── excel/                      # ExcelJS reader/writer chuẩn biểu mẫu in
│   │   ├── master-data/                # Danh mục dùng chung + Quản lý tài khoản & Nhật ký
│   │   ├── registry/                   # ModuleRegistry (cắm thêm module mới độc lập)
│   │   └── ui/                         # AppShell, LoginPage, ConfirmDialog
│   └── modules/
│       ├── hssv-tach-so-thu/           # [MODULE 1] engine/, io/, components/, pages/, store/
│       └── _template-module/           # Khuôn mẫu tạo nhanh Module 2, 3..N
└── package.json
```

---

## 5. Lộ trình Triển khai (Cập nhật tiến độ thực tế)

| Giai đoạn | Nội dung triển khai | Trạng thái & Tiêu chí |
|---|---|---|
| **Bước 1: Core + Pure Engine + Vitest (Local)** | - Khởi tạo React + Vite + TS + Tailwind.<br>- Xây `core/math` (`[S, E]` + `decimal.js`), IndexedDB store, `ModuleRegistry`.<br>- Xây Pure Calculation Engine Module 1 (`D03a-TS` / `B02a-TS`, tham số động, QĐ 2222 / QĐ 726, `D11a-TS`, `C12-TS`, `CSSKBĐ`) + bộ Vitest. | **Đã hoàn thành 100%** |
| **Bước 2: Giao diện Core + Module 1 (Local)** | - Đăng nhập + phân quyền 3 vai trò (thêm xóa & đổi vai trò tài khoản) + `ConfirmDialog`.<br>- Danh mục đơn vị song song Mã ĐV cũ/mới + sửa dòng đồng bộ toàn hệ thống; 5 báo cáo & bảng xem trước dùng Mã ĐV mới.<br>- Bảng chi tiết đơn vị: 5 tab (đặt `Import dữ liệu` đầu tiên), chế độ Sửa/Lưu/Hủy an toàn cho cả dòng PS & UNC, thanh tổng hợp `Tổng UNC − Tổng PS`, chọn `Tháng kiểm tra` chung & khóa `Gửi duyệt` khi chưa đủ 4 điều kiện. | **Đã hoàn thành 100%** |
| **Bước 2.5: Parser & Logic Import Mẫu Thực tế (10 file `Mau Import`)** | - **6 mục Import toàn hệ thống (`1..6`):** kiểm tra lỗi & `ImportPreviewModal`, khớp Mã ĐV mới, tự đổi dấu `Tiền cuối kỳ` C12 trước khi đối chiếu.<br>- **Import cấp đơn vị (`7..10`):** tách 2 phân hệ **Import UNC** & **Import Phát sinh** (lưu đệm IndexedDB `0 MB` Cloud, chọn nhiều file `D03a-TS`, chuẩn hóa lương giảm từ `PS tăng giảm`, bỏ qua lương = 0, phân biệt `DEN_THANG` vs tháng hết HSD, 4 nhóm cảnh báo xuất Excel, gom nhóm & tách đợt theo `MA_QT` + `Loại PS`). | **Đã hoàn thành 100%**<br>(28/28 Vitest pass; Build xanh) |
| **Bước 3: Kết nối Supabase + GitHub Pages + Cron chống pause + DuckDB Engine** | - Đồng bộ schema mới (`ma_don_vi_moi`, tham số động, `so_unc`, `nsnn_rounding_mode`, `chi_theo_d11`) lên SQL migrations + RLS 3 vai trò.<br>- Chuyển sang `SupabaseAdapter`, triển khai GitHub Pages + GitHub Actions cron giữ thức Supabase Free để thử nghiệm dữ liệu thật trên bản chính thức.<br>- Tích hợp `core/local-engine` (**DuckDB-Wasm + OPFS**) cho Module 2, 3… (khi mở rộng). | **Bước tiếp theo (sẵn sàng triển khai)** |
