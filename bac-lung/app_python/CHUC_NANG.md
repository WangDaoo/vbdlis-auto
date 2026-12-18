# VBDLIS Auto – Bắc Lũng v44: tóm tắt chức năng để dựng thiết kế giao diện

Tài liệu này liệt kê **mọi chức năng, vùng màn hình, nút, trạng thái và thông báo** của bản Python + tkinter hiện tại (`dist\VbdlisAuto-BacLung.exe`). Mục đích là để vẽ lại giao diện mà không phải đọc mã.

---

## 1. Ứng dụng làm gì

| # | Chức năng | Ghi chú |
|---|---|---|
| 1 | Nạp file Excel / CSV hồ sơ, 1 TB một dòng hoặc dạng dọc | Mở thẳng bằng `python -m vbdlis_auto "đường_dẫn.xlsx"` hoặc bấm «Chọn file…» |
| 2 | Kiểm tra dữ liệu trước khi chạy | Ba mức: ⛔ lỗi cứng / 🔧 tự chuẩn hóa / ⚠ cảnh báo |
| 3 | Sửa dữ liệu trực tiếp trong app | Cửa sổ DataEditor: thêm/sửa/xóa dòng, nạp thêm CSV, lưu có sao lưu tự động |
| 4 | Đăng nhập VBDLIS cho mỗi luồng | Thủ công hoặc Tự động (hàng loạt bằng mật khẩu + mã Google Authenticator). App không lưu mật khẩu hay mã OTP |
| 5 | Chạy nhiều hồ sơ cùng lúc, 1–32 luồng | Mỗi luồng = một Chrome riêng (hồ sơ riêng, cổng riêng) |
| 6 | 3 giai đoạn A / B / C | A: Tiếp nhận (trạng thái ○); B: Nhập đơn (trạng thái ◐); C: Hoàn tất & trả hồ sơ (trạng thái ✓) |
| 7 | Lưu kho hồ sơ quét – Bắc Lũng | Đẩy Đơn đăng ký + Thông báo lên VBDLIS. Từ 03/12/2026: 1 Thông báo gộp mọi thửa (`KH 2959.07498.<tờ>.<thửa>….DDK.pdf` + `….TBXN.pdf`, Mô tả = tên file). Đợt trước: `DDK.pdf` + 1 file `TBT <tờ>_<thửa>.pdf` mỗi thửa |
| 8 | Cập nhật trạng thái realtime | Bảng TB, bảng luồng, thanh tiến độ, nhật ký |
| 9 | Tạm dừng, chạy tiếp, dừng an toàn | Dừng an toàn chờ bước hiện tại xong |
| 10 | Nhớ tiến độ theo từng file Excel | Lần sau bỏ qua TB đã xong; TB cần kiểm tra tay không tự chạy lại |
| 11 | Xuất file kết quả `.xlsx` | Thêm 7 cột, tô màu, sheet Tổng hợp |
| 12 | Chế độ Mô phỏng | Không vào trang thật; tung lỗi giả theo tỉ lệ cài đặt |
| 13 | Chạy ở màn hình đang mở (chạy lẻ 1 bước) | Đọc màn hình Chrome hiện tại, hỏi xác nhận, chạy đúng bước đó |
| 14 | Dò số biên nhận trên VBDLIS (chỉ đọc) | Ghép SBN từ danh sách thụ lý theo tên chủ + thửa đất |
| 15 | Xác nhận tay (TB ⚠) | Người dùng kiểm tay trên VBDLIS rồi bấm «Đã kiểm» để mở khóa |

---

## 2. Bố cục cửa sổ chính

```
┌ Tệp  Chạy  Xem  Nâng cao ────────────────────────────────────────────────────────────────────────┐
│ 1. Cài đặt › 2. Dữ liệu › 3. Chạy › 4. Kết quả        Tiếp theo: …                               │
├──────────────────────────────────────────────────────────────────┬───────────────────────────────┤
│ [Tổng quan][Luồng & đăng nhập][Giấy tờ][Cài đặt]                 │ 1. Cài đặt · Phiên đăng nhập  │
│  ô đếm · bảng luồng · bảng lỗi kiểm tra dữ liệu                  │    trạng thái + «Đăng nhập…»  │
├ Bảng dữ liệu Excel ──────────────────────────────────────────────┤ 2. Dữ liệu: file Excel,       │
│ [Tìm…]       ✎ Sửa dữ liệu  » Chạy lại lỗi KT (khi có)  x/y dòng │    thư mục Thông báo          │
│ [Tất cả][Chưa chạy][Dở dang][✓ Xong][⏸ Hoãn]…  (hàng riêng)      │ 3. Chạy: giai đoạn 1/2/3,     │
│ □ │ Số TB │ Số biên nhận │ Trạng thái │ Bước │ Vấn đề / Lỗi │ …  │    Chạy thử, Ẩn Chrome        │
├ Thông báo lỗi ───────────────┬ Nhật ký hoạt động ────────────────┤ 4. Kết quả: Xuất, Ảnh lỗi     │
│ mã lỗi · TB · cách xử lý     │ giờ · luồng · việc đang làm       │ Hồ sơ đang chọn  ‹ TB ›       │
│                              │                                   │ Điều khiển: ▶ Chạy ‖ ■ (đáy)  │
├──────────────────────────────┴───────────────────────────────────┴───────────────────────────────┤
│ Tổng N TB · ✓ · ◐ · ⚠ · ✗ · Chờ                              Chế độ: Mô phỏng · Chạy thử         │
└──────────────────────────────────────────────────────────────────────────────────────────────────┘
```

- Tiêu đề cửa sổ: `"VBDLIS Tự Động – Bắc Lũng"` (ui.py · `App.__init__`)
- Kích thước mặc định: `min(1600, màn_hình-40)` × `min(950, màn_hình-90)`, căn giữa; tối thiểu 1200×700 (ui.py · `App.__init__`)
- Tầng trên, tầng giữa, tầng dưới kéo được (PanedWindow dọc).
- Cột phải chạy suốt chiều cao; hộp «Điều khiển» luôn ở đáy cột phải, không bị cắt.

---

## 2a. Thanh 4 bước (đầu cửa sổ)

Nằm ngang phía trên, trước Notebook (ui.py · `App._build_stepper`):

| Khoá bước | Nhãn | Màu tô theo trạng thái |
|---|---|---|
| `cai` | 1. Cài đặt | Xanh lá = xong; cam = được nhưng nên xem; đỏ = đang chặn |
| `du` | 2. Dữ liệu | Xanh dương = việc tiếp theo cần làm; xám = chưa tới |
| `chay` | 3. Chạy | (tương tự) |
| `kq` | 4. Kết quả | (tương tự) |

- Mỗi nhãn có `cursor="hand2"`, bấm → cuộn tới đúng chỗ làm bước đó (`_goto_step`).
- Bên phải thanh: dòng **«Tiếp theo: …»** bấm cũng tới đúng chỗ; văn bản thay đổi theo trạng thái thật.

Các câu gợi ý điển hình (ui.py · `App._paint_stepper`):
- Bước 1 chưa xong: `"Đăng nhập VBDLIS cho các luồng – bấm «Đăng nhập…» ở hộp 1"`
- Bước 2 chưa chọn file: `"Chọn file Excel ở hộp «2. Dữ liệu»"`
- Bước 3 sẵn sàng: `"Bấm ▶ Chạy (F5): <giai đoạn> · Chạy thử"` hoặc `"· chạy THẬT"`
- Bước 3 đang chạy: `"Đang chạy – theo dõi tiến độ ở đáy khung bên phải; Tạm dừng / Dừng an toàn khi cần."`
- Bước 4: `"Tiếp theo: xuất file …_ketqua.xlsx ở hộp «4. Kết quả»"`

---

## 3. Các tab tầng trên

Notebook gồm 4 tab theo thứ tự: **Tổng quan**, **Luồng & đăng nhập**, **Giấy tờ**, **Cài đặt** (ui.py · `App._build_top`).

### 3.1 Tab «Tổng quan»

- **Hàng đếm 1** (4 ô): `Tổng số TB` / `Đạt chuẩn (chạy được)` / `Bỏ qua (lỗi Excel)` / `Đã xong (✓)` (ui.py · `App._build_tab_overview`)
- **Bảng luồng**: cột `Luồng / Cổng debug / Tài khoản VBDLIS / Số tab / TB đang làm / Trạng thái luồng`; bấm đúp → ẩn/hiện Chrome; chuột phải → menu (ui.py · `App._build_tab_overview`)
- **Hàng đếm 2** (4 ô): `Đang chờ Lãnh đạo (◐)` / `Cần kiểm tra tay (⚠)` / `Lỗi lúc chạy (✗)` / `Cầu dao lỗi liên tiếp` (ô 4 bị ẩn trong v44, chỉ hiện ở menu Nâng cao) (ui.py · `App._build_tab_overview`)
- **Bảng lỗi kiểm tra dữ liệu**: cột `Mã / Mức / Số TB / Vị trí / Nội dung kiểm tra dữ liệu` (ui.py · `App._build_tab_overview`)

### 3.2 Tab «Luồng & đăng nhập»

Nơi duy nhất đổi số luồng, cách đăng nhập, thư mục phiên Chrome (ui.py · `App._build_tab_workers`).

- **Hàng 1**: Spinbox số luồng (1–32) + nút **«+ Thêm luồng»** / **«− Bớt luồng»** + radio **«Thủ công»** / **«Tự động»** + nút **«Mở Chrome đăng nhập»** (đổi thành **«Tự động đăng nhập…»** khi chọn «Tự động») (ui.py · `App._build_tab_workers`)
- **Hàng 2** (luồng đang chọn, chưa chọn = tất cả): nút **«Kiểm phiên»** / **«Ẩn»** / **«Hiện»** / **«Đóng Chrome»** + menu **«Xếp cửa sổ ▾»** (Lưới kín màn hình / Lưới 3/5 bên phải (chừa chỗ cho app) / Lưới nửa trái màn hình / Xếp chồng lệch nhau / Đưa app lên trên cùng) + ô tick **«Hiện tiến độ trên Chrome»** (ui.py · `App._build_tab_workers`)
- **Hàng 3**: ô readonly thư mục lưu phiên + nút **«Chọn thư mục…»** / **«Mặc định»** / **«Mở thư mục»** (ui.py · `App._build_tab_workers`)
- **Nhãn tóm tắt** `l_wsum`: `"n luồng · Đăng nhập: Tự động/Thủ công · ▶ đang làm n · ● rảnh n · …"` (ui.py · `App._build_tab_workers`)
- **Bảng chi tiết luồng** (height=18): cột `Luồng / Cổng / Hồ sơ Chrome / Tài khoản / Cửa sổ / Số tab / TB đang làm / Bước đang làm / Bắt đầu TB / Đã làm / Lỗi / Ghi chú` (ui.py · `App._build_tab_workers`); bấm đúp → ẩn/hiện Chrome; chuột phải → menu

### 3.3 Tab «Giấy tờ»

- Đầu tab: nhãn thư mục Thông báo đang dùng (chỉ hiện) + nút **«Mở thư mục»** + link `"Chọn / đổi ở hộp «2. Dữ liệu» bên phải"` (ui.py · `App._build_gt_dir_info`)
- **4 ô đếm hàng 1**: `TB đủ Đơn + Thông báo` / `TB thiếu file` / `Đường dẫn dài (P03)` / `Lỗi file` (ui.py · `App._build_top`)
- **Bảng file**: cột `Số TB / Loại hồ sơ quét / Đường dẫn / Kiểm tra`; bấm đúp → mở file PDF (ui.py · `App._build_top`)
- **3 ô đếm hàng 2**: `Giai đoạn 3 (Hoàn tất)` / `Đã trả hồ sơ (✓)` / `Cần kiểm tra tay (⚠)` (ui.py · `App._build_top`)
- **Bảng lỗi file**: cột `Số TB / Vị trí / Mã / Mức / Chi tiết` (ui.py · `App._build_top`)

### 3.4 Tab «Cài đặt»

Tab duy nhất nằm trong ScrollFrame (cuộn được). Chú thích đầu: «Bước 1 – các cài đặt ít đổi (lưu một lần)» (ui.py · `SettingsPanel.__init__`).

**Chế độ chạy**:
- Radio `"Mô phỏng (không vào VBDLIS)"` (mặc định) / `"Thật (VBDLIS)"` (ui.py · `SettingsPanel.__init__`)

**Tài khoản chuyển tiếp** (ui.py · `SettingsPanel.__init__`):
- «Tài khoản đang dùng (đúng chữ ở đầu trang VBDLIS)» – mặc định: trống
- «Chuyên viên nhận (bước 2 và 5. Trả kết quả)» – mặc định: trống
- «Lãnh đạo nhận (3. Lãnh đạo UBND xã)» – mặc định: trống

**Hồ sơ VBDLIS – Xã Bắc Lũng** (ui.py · `SettingsPanel.__init__`):
- «Phường/Xã (mã hoặc chữ đầu)» – mặc định: `"7498"`
- «Quy trình (mã hoặc chữ đầu)» – mặc định: `"BNI_XA_KH2959_DK_KCG"`
- «Điều kiện cấp giấy» (Combobox, 4 lựa chọn) – mặc định: `"Chưa đủ điều kiện cấp giấy"`
- Ô tick `"Đăng ký lần đầu"` – mặc định: bật
- «Nơi cấp mặc định» – mặc định: `"Cục Cảnh sát Quản lý hành chính về TTXH"`

**Thửa đất (áp cho mọi thửa)** (ui.py · `SettingsPanel.__init__`):
- «Nông nghiệp – thời hạn» – mặc định: `"50 năm kể từ ngày cấp Giấy chứng nhận"`
- «Nông nghiệp – nguồn gốc» – mặc định: `"Nhà nước giao đất không thu tiền sử dụng đất"`
- «Đất ở (ONT) – thời hạn» – mặc định: `"Lâu dài"`
- «Đất ở (ONT) – nguồn gốc (mã/chữ)» – mặc định: `"2"`

**Lưu kho hồ sơ quét & Hoàn tất (giai đoạn 3)** (ui.py · `SettingsPanel.__init__`):
- «Loại của dòng ĐƠN ĐĂNG KÝ» – mặc định: `"Đơn đăng ký"`
- «Loại của dòng THÔNG BÁO THỬA …» – mặc định: `"Thông báo xác nhận kết quả đăng ký"`
- Ô tick **«Tự Kết ISO»** – mặc định: bật; bỏ tích = app dừng trước bước Kết ISO, chờ người dùng Kết tay

**Nhóm Nâng cao** – nút **«► Nâng cao (độ trễ, Chrome, chế độ nhẹ, mô phỏng)»** ẩn/hiện (ui.py · `SettingsPanel.__init__`):
- «Nghỉ giữa thao tác (ms)» – mặc định: 1500
- «Địa chỉ VBDLIS» – mặc định: `"https://bgi.mplis.gov.vn/"`
- «Chrome (trống = tự tìm)» – mặc định: trống (tự tìm qua registry / PROGRAMFILES / PATH)
- «chromedriver (trống = tự tải)» – mặc định: trống (Selenium Manager tự tải lần đầu)
- Ô tick «Chế độ nhẹ – không tải ảnh/font, ẩn khối nặng, không chờ trang tải hết» – mặc định: tắt
- «Không tải (mẫu địa chỉ)» – mặc định: `*.png *.jpg … *.woff2 *google-analytics.com*`
- «Ẩn khối (bộ chọn CSS)» – mặc định: trống
- «Mô phỏng – lỗi giả»: Spinbox % lỗi (mặc định 15) + hệ số thời gian (mặc định 1.0)

**Dòng cuối**: `"Dữ liệu app: <data_dir>  ·  Không lưu mật khẩu / mã OTP."` (ui.py · `SettingsPanel.__init__`)

**Nút «Lưu cài đặt»** (style Run.TButton) – mờ khi đang chạy.

> Hai ô «Tên giấy tờ lúc Tiếp nhận» và «Loại dòng GIẤY TỜ» đã bỏ khỏi UI từ v44 (giá trị vẫn giữ trong settings.json).

---

## 4. Khung bên phải – các hộp

Khung bên phải chạy suốt chiều cao cửa sổ. Các hộp theo thứ tự (ui.py · `App._build_side`):

### 4.1 Hộp «1. Cài đặt · Phiên đăng nhập»

- Nhãn trạng thái từng luồng (≤6 luồng): `"L{n} ({cổng}): ● {trạng thái}"` hoặc dòng tóm tắt khi >6 luồng (ui.py · `App._paint_session`)
- Màu chấm theo trạng thái phiên: xanh lá = ok; cam = vbdlis/other/otp; đỏ = login/tabs/err; xám mờ = off/chưa kiểm
- Nút: **«Đăng nhập…»** – luôn bấm được, mở cửa sổ LoginDialog
- Dòng chữ xanh: `"{n} luồng · Đăng nhập Tự động/Thủ công – đổi ở tab «Luồng & đăng nhập» →"` – bấm → chuyển sang tab «Luồng & đăng nhập»
- Dòng chữ xanh thứ 2: `"Tài khoản, quy trình, Tự Kết ISO… → tab «Cài đặt»"` – bấm → mở tab Cài đặt

### 4.2 Hộp «2. Dữ liệu (.xlsx / CSV UTF-8)»

- Ô đường dẫn file (readonly): hiển thị đường dẫn file đang nạp hoặc `"(chưa chọn file)"`
- Nút **«Chọn file…»** và **«Kiểm tra»** (hàng 2 nút)
- 3 nhãn đếm lỗi: BLOCK (đỏ) / FIX (xanh dương) / WARN (cam)
- Nhãn gợi ý: hiện khi có lỗi file hoặc TB lỗi dữ liệu
- Đường phân cách
- Nhãn: `"Thư mục Thông báo (file PDF ký số từng TB) – chỉ cần cho giai đoạn 3 «Hoàn tất & trả hồ sơ»:"` (ui.py · `App._build_side`)
- Ô nhập đường dẫn thư mục Thông báo (placeholder `"Dán đường dẫn thư mục Thông báo…"`)
- 3 nút hàng ngang: **«Chọn…»** / **«Tự lọc»** / **«Bỏ»**
- Nhãn gợi ý thư mục (ui.py · `App._refresh`): **xám** = chưa gán (chỉ cần cho giai đoạn 3); **xanh lá** = mọi TB đủ file Đơn + Thông báo; **cam** = có TB thiếu / sai file (xem tab «Giấy tờ»); **đỏ** = không thấy thư mục nữa – chọn lại
- Thư mục chọn là **thư mục đợt** (hoặc thư mục cha của các thư mục `TB <số>`); app tìm `TB <số>` sâu tối đa 3 tầng (scan_dir.py · `find_tb_dirs_all`). Kiểu 03/12/2026 một số TB có 3 thư mục: `TB WORD - …\TB <số>` (.docx), `TB PDF - …\TB <số>` (chỉ TBXN) và `<Thôn> <dd.mm>\TB <số>` (DDK + TBXN). App dùng thư mục đủ Đơn + Thông báo nhất; 2 thư mục cùng mức (vd 2 thôn cùng có `TB <số>`) → cảnh báo P14
- Nút **«Tạo file mẫu…»** / **«Xuất TB lỗi…»**
- Khi đang chạy: hầu hết ô/nút bị mờ

### 4.3 Hộp «3. Chạy»

- Nhãn: `"Giai đoạn sẽ làm (TB nào xong phần nào thì tự bỏ phần đó):"` (ui.py · `App._build_side`)
- 3 ô tick giai đoạn:
  - `"1. Tiếp nhận"` – mặc định: bật
  - `"2. Nhập đơn"` – mặc định: bật
  - `"3. Hoàn tất & trả hồ sơ"` – mặc định: tắt; bật ⟺ đã gán thư mục Thông báo; ô mờ kiểu `"Dim.TCheckbutton"` khi chưa gán; bấm ô khi chưa gán → mở hộp thoại chọn thư mục
- Dòng gợi ý: hiện khi chưa tích ô nào, chưa thấy thư mục, hoặc ô 3 cần thư mục
- Đường phân cách
- Hàng 2 ô: **«Chạy thử»** (mặc định: bật) / **«Ẩn Chrome»** (mặc định: tắt)
- Hàng «Chỉ chạy luồng»: ô nhập + nhãn `"(trống = mọi luồng)"`; mặc định trống
- Nhãn kế hoạch `l_auto`: mô tả việc lượt tới sẽ làm cho bao nhiêu TB
- Khi đang chạy: 3 ô giai đoạn, 2 ô tick, ô luồng đều disabled

### 4.4 Hộp «Điều khiển» – luôn ở đáy khung bên phải

- Nút **«▶ Chạy»** (style Run.TButton, to, đậm):
  - Khi có TB tick: hiển thị `"▶ Chạy (n dòng đã chọn)"`
  - Phím tắt: F5
  - Mờ khi: đang chạy / chưa nạp file / chưa tích giai đoạn / lỗi dữ liệu chặn hết
  - Tooltip khi mờ: `"Chưa chạy được: <lý do>"`
  - Chế độ Thật + không chạy thử → hiện hộp xác nhận trước khi chạy
- Nút **«‖ Tạm dừng»** / **«■ Dừng an toàn»** (hàng 2 nút):
  - Mờ khi chưa chạy hoặc đang dừng
  - Khi đang tạm dừng: «‖ Tạm dừng» đổi thành **«▶ Chạy tiếp»**
  - Khi đang dừng an toàn: «■ Dừng an toàn» đổi thành **«… đang dừng»**
- Thanh tiến độ (Progressbar)
- Nhãn tiến độ: `"n / N TB lượt này · pct% · đã chạy …"` hoặc tóm tắt khi không chạy

### 4.5 Hộp «4. Kết quả»

- Nút **«Xuất …_ketqua»** / **«Ảnh lỗi»**
- «Xuất …_ketqua»: mờ khi chưa có dữ liệu hoặc đang chạy

### 4.6 Hộp «Hồ sơ đang chọn»

Đặt sau hộp «4. Kết quả» trong khung cuộn (đi theo dòng đang chọn trong bảng) (ui.py · `App._build_side`):

- Nút **«‹»** / **«›»**: TB trước / sau trong bảng
- Nhãn trung tâm: `"TB {n} · {tên chủ 1}"` hoặc `"(chọn 1 dòng trong bảng)"`
- Combobox trạng thái (disabled khi chưa chọn dòng) – 6 lựa chọn:
  - `"○ Chưa làm"`
  - `"○ Đã tiếp nhận (còn Nhập đơn)"`
  - `"◐ Đã chuyển LĐ (còn 5 tác vụ)"`
  - `"✓ Xong (đã trả kết quả)"`
  - `"⏸ Tạm hoãn"`
  - `"↺ Làm lại từ Tiếp nhận (xoá lịch sử)"`
- Nhãn gợi ý: việc lượt sau sẽ làm với TB này
- Nút **«→ TB chưa xong»** / **«Chi tiết…»**

---

## 5. Bảng dữ liệu Excel (tầng giữa)

Tiêu đề LabelFrame: `"Bảng dữ liệu Excel (cập nhật realtime — chuột phải dòng ⚠ để mở khóa)"` (ui.py · `App._build_mid`).

### 5.1 Hàng 1 (trên bảng)

- Ô tìm kiếm (bên trái, width=26): placeholder `"Tìm Số TB / Số biên nhận…"`, tìm theo số TB / số biên nhận / tên chủ; Esc xóa
- Nút **«✎ Sửa dữ liệu»** (bên phải): mở DataEditor (Ctrl+E)
- Nút **«» Chạy lại lỗi kỹ thuật (n)»**: chỉ hiện khi có TB lỗi mã K- (`nk > 0`); mờ khi đang chạy
- Nhãn **«Hiển thị x / y»** (bên phải ngoài cùng)
- Nút **«▲ Thu gọn trên»**: bị ẩn từ v44 (`b_collapse.pack_forget()`, ui.py · `App._build`)

### 5.2 Hàng 2 – Chip lọc (tự xuống dòng)

| Chip | Chú thích |
|---|---|
| Tất cả | Hiện toàn bộ |
| Chưa chạy | ST_CHUA / ST_CHO |
| Dở dang | ○ / ◐ / ◇ |
| ✓ Xong | ST_XONG |
| ⏸ Hoãn | ST_HOAN |
| Cần kiểm tra tay | ST_KIEMTAY |
| Lỗi Excel | ST_DULIEU |
| Lỗi lúc chạy | ST_LOI |

Chip đang bật: style `"ChipOn.TButton"` (nền xanh đậm, chữ trắng). Chip tắt: style `"Chip.TButton"`.

Chip **«Đang lọc TB {n} ×»**: hiện khi đang chọn 1 TB (bấm → bỏ lọc TB) (ui.py · `App._build_mid`).

**Dải thông báo** trên bảng (ui.py · `App._paint_banner`): mỗi lúc chỉ hiện 1 dải, xét theo thứ tự dưới đây.

| Khi nào | Màu | Nút |
|---|---|---|
| Luồng gặp CAPTCHA | Cam | «▶ Tiếp tục» |
| Đang tạm dừng | Nâu cam | «▶ Chạy tiếp» |
| Có luồng đã dừng (mất phiên, Chrome sập…) | Đỏ | «Mở đăng nhập» |
| Có TB `⚠ Cần kiểm tra tay` | Cam | «Xem các TB này» |
| Lỗi dữ liệu chặn cả lượt chạy | Đỏ | «Xem TB lỗi» |
| Có TB lỗi dữ liệu sẽ bị bỏ qua | Nâu cam | «Xem TB lỗi» |
| Lưu ý cấp file | Nâu cam | «Ẩn» |

### 5.3 Cột bảng

| Cột | Độ rộng | Ghi chú |
|---|---|---|
| `#0` (ô tick □) | 30px | Bấm tiêu đề → tick/bỏ-tick tất cả dòng đang hiện |
| Số TB | 62px | |
| Số biên nhận | 210px | |
| Trạng thái | 150px | |
| Bước | 175px | |
| Luồng | 52px | |
| Vấn đề / Lỗi | 330px (co giãn) | |
| Cảnh báo | 100px | |
| Thời điểm | 118px | |

### 5.4 Màu nền dòng

| Tag | Màu nền | Nhóm |
|---|---|---|
| `ok` | #E8F5E9 (xanh lá nhạt) | Xong |
| `mid` | #FFFDE7 (vàng nhạt) | Dở dang (○ ◐ ◇); TB Chưa chạy / Chờ chỉ có cảnh báo |
| `err` | #FFEBEE (đỏ nhạt) | Lỗi (✗); TB Chưa chạy / Chờ có lỗi cứng ⛔ |
| `manual` | #FFF3E0 (cam nhạt) | Cần kiểm tay |
| `running` | #E3F2FD (xanh dương nhạt) | Đang chạy |
| `paused` | #ECEFF1 (xám nhạt) | Tạm hoãn |

Dòng TB «Chưa chạy» / «Chờ» (ui.py · `App._row_tag`, `bucket`, `needs_look`): có lỗi cứng ⛔ → `err` (đỏ nhạt); không có ⛔ nhưng có cảnh báo ⚠ hoặc đã ghi lỗi (vd. bị trả lại hàng đợi) → `mid` (vàng nhạt); còn lại không màu.

### 5.5 Tương tác bảng

- **Bấm ô □** (cột #0): tick / bỏ tick TB đó → nút Chạy đổi thành «▶ Chạy (n dòng đã chọn)»
- **Bấm đúp** dòng: nếu TB có ảnh lỗi → mở ảnh; không → mở cửa sổ Chi tiết TB
- **Chọn dòng (single click)**: các tab phía trên chỉ hiện TB đó; hộp «Hồ sơ đang chọn» cập nhật
- **Chuột phải** dòng – menu ngữ cảnh:
  - «Xem ảnh chụp lỗi» (mờ nếu chưa có ảnh)
  - «Chạy riêng TB này» (mờ khi đang chạy hoặc TB lỗi dữ liệu)
  - «Chi tiết TB…»
  - ---
  - «✎ Sửa dữ liệu TB này…» (mờ khi đang chạy)
  - «➕ Thêm TB mới…» (mờ khi đang chạy)
  - «🗑 Xoá TB này khỏi file…» (mờ khi đang chạy)
  - ---
  - «Đã kiểm — đánh dấu xong bước này ({bước})» – chỉ bật khi TB ⚠ Cần kiểm tra tay, không đang chạy
  - «Cho chạy lại từ đầu giai đoạn» – chỉ bật khi trạng thái ST_KIEMTAY
  - ---
  - «Đặt trạng thái – TB {n} / {n} TB đã tick» (submenu 6 mục, mờ khi đang chạy)
  - «Dò số biên nhận trên VBDLIS (chỉ đọc)…» (mờ khi đang chạy)

---

## 6. Trạng thái và màu

### 6.1 Trạng thái TB

| Hằng | Ký hiệu | Chữ hiển thị | Màu nền dòng |
|---|---|---|---|
| ST_CHUA | — | `"Chưa chạy"` | Không màu; đỏ nhạt nếu có lỗi cứng ⛔, vàng nhạt nếu có cảnh báo ⚠ |
| ST_CHO | — | `"Chờ"` | Như «Chưa chạy» (bị trả lại hàng đợi → vàng nhạt) |
| ST_DANG | ▶ | `"đang chạy"` | #E3F2FD (xanh dương nhạt) |
| ST_TIEPNHAN | ○ | `"○ Đã tiếp nhận"` | #FFFDE7 (vàng nhạt) |
| ST_CHUYENLD | ◐ | `"◐ Đã chuyển LĐ"` | #FFFDE7 (vàng nhạt) |
| ST_XONG | ✓ | `"✓ Xong"` | #E8F5E9 (xanh lá nhạt) |
| ST_DULIEU | ✗ | `"✗ Dữ liệu"` | #FFEBEE (đỏ nhạt) |
| ST_LOI | ✗ | `"✗ Lỗi"` | #FFEBEE (đỏ nhạt) |
| ST_KIEMTAY | ⚠ | `"⚠ Cần kiểm tra tay"` | #FFF3E0 (cam nhạt) |
| ST_CHAYTHU | ◇ | `"◇ Chạy thử xong"` | #FFFDE7 (vàng nhạt) |

TB đang **⏸ Tạm hoãn** (cờ `hoan`, không phải hằng trạng thái): nền #ECEFF1 (xám nhạt) dù trạng thái là gì, trừ lúc đang chạy.

### 6.2 Nhóm (bucket) và màu ô đếm

| Khoá | Nhãn | Màu chữ |
|---|---|---|
| xong | ✓ Xong | #15803d (xanh lá) |
| do | ◐ Dở dang | #b45309 (cam) |
| dang | ▶ Đang chạy | #1d4ed8 (xanh dương) |
| chua | ○ Chưa chạy | #6b7280 (xám) |
| loi | ⛔ Lỗi | #b91c1c (đỏ) |
| kiemtay | ⚠ Kiểm tay | #c2410c (cam đậm) |
| hoan | ⏸ Tạm hoãn | #6b7280 (xám) |

### 6.3 Trạng thái / màu chấm phiên đăng nhập luồng

| Mã | Màu chấm |
|---|---|
| ok | Xanh lá |
| vbdlis / other / otp | Cam |
| login / tabs / err | Đỏ |
| off (chưa kiểm) | Xám mờ |

### 6.4 Mức lỗi kiểm tra dữ liệu

| Ký hiệu | Mức | Màu chữ | Tác động |
|---|---|---|---|
| ⛔ | Lỗi cứng | #b91c1c (đỏ) | Khóa chạy TB đó (lỗi cấp file thì khóa cả nút Chạy) |
| 🔧 | Tự sửa | #1d4ed8 (xanh dương) | App đã chuẩn hóa, chỉ ghi nhận |
| ⚠ | Cảnh báo | #b45309 (nâu cam) | Vẫn chạy được |

---

## 7. Tầng dưới

### 7.1 Vùng «Thông báo lỗi» (bên trái)

LabelFrame trong PanedWindow ngang (ui.py · `App._build_bot`):
- Widget Text (Consolas 9pt, readonly, wrap=word), cuộn tự ẩn
- Màu chữ theo thẻ: đỏ=⛔, cam=⚠, xanh lá=✓, xanh dương=◇, mờ=↻
- Chỉ hiện dòng mức ⛔ và ⚠

### 7.2 Vùng «Nhật ký hoạt động» (bên phải)

LabelFrame (ui.py · `App._build_bot`):
- Widget Text tương tự «Thông báo lỗi»
- Hiện tất cả cấp (⛔ ⚠ ✓ ◇ ↻ ℹ)
- Giữ tối đa 2000 dòng; không có cột/lọc riêng
- Nhật ký ghi ra file `<data_dir>\logs\app_YYYYMMDD.log`

### 7.3 Thanh trạng thái đáy

Nằm cuối cùng `side="bottom"` (ui.py · `App._build_status`):
- Nhãn trái `l_stat`: `"Tổng N TB · ✓ n · ◐ n · ⚠ n · ✗ n · Chờ n [· ⏸ n] [· ▶ n]"`
- Nhãn phải `l_mode`: `"Chế độ: Mô phỏng · Chạy thử (an toàn)"` hoặc `"Thật (VBDLIS) · Bấm thật các nút ⚠ [· Ẩn Chrome]"` – màu đỏ khi chạy thật không chạy thử

---

## 8. Luồng chạy

### 8.1 Các giai đoạn và bước (⚠ = nút không hoàn tác được)

**Giai đoạn A – Tiếp nhận**, kết thúc → trạng thái `○ Đã tiếp nhận`:

1. `Mở Tiếp nhận hồ sơ`
2. `Điền Phường/Xã, Quy trình`
3. `Thêm thửa <tờ>.<thửa>` – **chỉ thêm thửa đầu** ở giai đoạn A; các thửa sau thêm ở Nhập đơn
4. `Điền người nộp`
5. `⚠ Lưu hồ sơ` – khoá M-LUUHOSO; sau khi Lưu, VBDLIS tự cấp Số biên nhận (app đọc từ trang CapNhatHoSo)
6. `Mở Xử lý hồ sơ` – tích ô «Đã xử lý» Tiếp nhận
7. `Chuyển tiếp → Chuyên viên`
8. `⚠ Thực thi → Chuyên viên` – khoá M-THUCTHI

Trường hợp rút gọn:
- **Đã có Số biên nhận**: plan A = 1 bước `"Đã có Số biên nhận – bỏ qua Tiếp nhận"` → bỏ hoàn toàn giai đoạn A
- **Đã Lưu lần trước** (đã có sbn_app, Tiếp nhận chưa xong): plan A rút còn 3 bước: `Mở lại hồ sơ đã lưu` → `Chuyển tiếp → Chuyên viên` → `⚠ Thực thi → Chuyên viên`

---

**Giai đoạn B – Nhập đơn**, kết thúc → trạng thái `◐ Đã chuyển LĐ`:

1. `Tìm hồ sơ`
2. `Mở Nhập đơn đăng ký – kiểm Mã đơn`
3. `⚠ Lấy Số thứ tự hồ sơ` – khoá M-SOTHUTU
4. `Thông tin đơn`
5. `Chủ 1 … Chủ N` – mỗi chủ 1 bước (Thêm → Cá nhân)
6. `Thửa <tờ>.<thửa>` cho mỗi thửa
7. `Đối chiếu`
8. `⚠ Lưu đơn – Hoàn tất` – khoá M-LUUHOSO
9. `Chuyển tiếp → Lãnh đạo`
10. `⚠ Thực thi → Lãnh đạo` – khoá M-THUCTHI

Sau bước 10: app dừng, chờ Lãnh đạo ký (không làm giai đoạn C liền). Lượt chạy sau tự làm 5 tác vụ.

---

**Giai đoạn C – Hoàn tất**, kết thúc → trạng thái `✓ Xong`:

1. `Tìm hồ sơ thụ lý`
2. `⚠ Cập nhật dữ liệu pháp lý` – khoá M-PHAPLY
3. `⚠ Lưu kho hồ sơ quét` – khoá M-LUUKHO

   Bắc Lũng v44 đẩy Đơn đăng ký + Thông báo, không đẩy file Giấy tờ (parsing.py · `chon_file`, engine.py · `ordered_scan_files` / `scan_docs`):
   - **Kiểu 03/12/2026 – 1 Thông báo gộp mọi thửa**: `KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf` + `….TBXN.pdf`. Tên phải ghi đúng bộ thửa của hồ sơ (so tờ/thửa bỏ số 0 đầu); có bản `_signed` thì lấy bản đó. Thứ tự đẩy: DDK → TBXN. **Mô tả và Tên giấy tờ = tên file bỏ `.pdf`** (và `_signed`), vd `KH 2959.07498.57.40-57.41.TBXN`; loại hồ sơ quét theo 2 ô «Loại của dòng …» ở tab Cài đặt.
   - **Tên quá 200 ký tự** (tính cả `.pdf`) thì người làm chia thành k bản giống hệt nhau (chép nguyên byte), mỗi bản một đoạn thửa liên tiếp. App nhận là một nhóm khi các bản cùng dung lượng, thửa không trùng nhau và gộp lại đủ bộ thửa (dò tối đa 12 file), rồi **chỉ đẩy 1 bản** – bản chứa thửa đầu của hồ sơ. Khác dung lượng / thiếu thửa → không đẩy bừa, báo P01.
   - Có Thông báo gộp thì file `TBT` trong thư mục không dùng (P04).
   - **Kiểu đợt trước**: `DDK.pdf` + N file `TBT <tờ>_<thửa>.pdf` (1 file/thửa); Mô tả «Đơn đăng ký» / `TBT <tờ>_<thửa>`. Thứ tự đẩy: DDK → TBT thửa 1 → TBT thửa 2 → …
   - Không có TBT nào khớp mà có 1 file TBXN tên khác → DDK + TBXN (giống Việt Yên). Nhóm `KH ….TBXN` chưa dùng được mà có đủ TBT từng thửa → đẩy TBT, cảnh báo P07.

4. `⚠ Kết ISO` – khoá M-KETISO; nếu cài đặt bỏ «Tự Kết ISO» → app dừng TB trước bước này, chờ người dùng Kết tay
5. `Chuyển tiếp → Trả kết quả`
6. `⚠ Thực thi → Trả kết quả` – khoá M-THUCTHI
7. `Mở lại hồ sơ – Trả hồ sơ`
8. `⚠ Trả hồ sơ` – khoá M-TRAHOSO

Trường hợp rút gọn:
- **Đã Thực thi nhưng chưa xong**: plan C = 2 bước: Mở lại hồ sơ + ⚠ Trả hồ sơ

---

### 8.2 Quy tắc chung

- Các luồng lấy TB từ **một hàng đợi chung** (`queue.Queue`). Mỗi luồng = 1 thread.
- Chạy lại: app bỏ qua TB đã xong, làm tiếp từ giai đoạn chưa xong theo trạng thái TB.
- **Tạm dừng**: mọi luồng chờ tại điểm `_pause.wait()` đầu vòng lặp bước.
- **Dừng an toàn**: luồng thoát sau bước hiện tại xong (không dừng giữa chừng bước).
- **Chạy thử** (`dry_run = True`): tại bước đầu tiên có mã khoá M-, app dừng TRƯỚC khi bấm, đặt trạng thái `◇ Chạy thử xong`.
- **Nút ⚠ không hoàn tác**: app ghi mốc `bam` trước khi bấm và mốc `xacnhan` sau khi trang xác nhận. Nếu lỗi nằm giữa hai mốc → TB thành `⚠ Cần kiểm tra tay`.
- **Mở khóa TB ⚠**: người dùng kiểm tay VBDLIS, bấm «Đã kiểm» trong menu chuột phải hoặc hộp xác nhận.
- **CAPTCHA**: app thử AI slider (thư viện `sider-captcha-solver`); nếu không được → đưa cửa sổ Chrome lên, chờ người dùng giải tay.
  Hộp captcha nhận theo phần tử (`#vbd-ajax-recaptcha` …), app không bấm nút nào của hộp đó. Giải xong (AI hoặc tay), app
  kiểm trang (bước JS `CAP_after`, np_lib v45): chờ captcha tắt, đóng hộp chỉ báo «… thành công» còn mở (vd. «Tải tập
  tin thành công»), ghi nhật ký «sau CAPTCHA trang đang ở: …» rồi làm tiếp đúng bước đang dở. Hộp hỏi / báo lỗi để nguyên
  cho bước sau xét. Lưu kho gọi lại «Cập nhật» sau captcha với cờ `again`: trang đã báo thành công cho lần bấm trước
  thì không bấm lần hai, chỉ đóng cửa sổ Hồ sơ quét và kiểm Lưu kho (thông báo «Tải tập tin thành công» hay thông báo
  nổi có từ trước lần bấm không được tính là «đã lưu»). Bấm Dừng lúc AI đang kéo → không kiểm trang, dừng ngay.
  CAPTCHA hiện SAU khi đã bấm một nút ⚠ khác (Pháp lý, Kết ISO, Thực thi, Lấy Số thứ tự…) → vẫn khoá M (kiểm tay):
  app không biết trang đã làm chưa, bấm lại có thể làm hai lần.
- **Thử lại K-**: lỗi K-TIMEOUT / K-KHONGTHAY / K-TRANG-LAI / K-CUASO-SAI → thử lại tối đa 2 lần.
- **Cầu dao W-5TB-LIEN**: 5 TB liên tiếp lỗi → luồng dừng (không tính W-THIEUFILE và W-KHONGTHAYHS).
- **Phiên hết / Chrome sập** (S-DANGXUAT / K-CRASH): luồng dừng. TB chưa có mốc chờ xác nhận (`pending_marks`) → `Chờ`, trả lại hàng đợi để luồng khác làm; TB đã có mốc `bam` chưa xác nhận → `✗ Lỗi` (kiểm VBDLIS trước khi chạy lại).

### 8.3 Xử lý lỗi lúc chạy

| Hành động | Ví dụ mã | Kết quả |
|---|---|---|
| Cảnh báo, chạy tiếp | W-SBN-DUNG, W-GTTT-TONTAI, W-THUA-TONTAI (thửa đầu đã có ở Tiếp nhận → không thêm ở Tiếp nhận, Nhập đơn thêm sau) | Ghi cảnh báo; TB tiếp tục |
| Bỏ qua TB, giữ trạng thái | W-KETISO-TAY, W-SBN-THIEU, W-CHOHOSO-LD / W-KHONGTHAYHS (giai đoạn 3) | Ghi cảnh báo; TB giữ trạng thái cũ (○ / ◐), không tính lỗi; lượt sau làm tiếp |
| Thử lại (tối đa 2 lần) | K-TIMEOUT, K-KHONGTHAY, K-TRANG-LAI, K-CUASO-SAI | Ghi `↻` trong nhật ký |
| Dừng TB, sang TB khác (skip_tb) | W-MADON, W-DOICHIEU, W-TOAST-LOI, W-TONTAI-MOITHUA (thửa đã tồn tại trong cửa sổ Nhập đơn – không lưu đơn thiếu thửa, theo tiện ích 1.22.3) | TB thành `✗ Lỗi`; luồng chuyển TB khác |
| Dừng luồng | S-DANGXUAT (mất phiên), K-CRASH (Chrome sập) | TB trả lại hàng đợi (TB đã có mốc `bam` chưa xác nhận → `✗ Lỗi`) |
| Dừng luồng (cầu dao) | W-5TB-LIEN | 5 TB lỗi liên tiếp |
| Khóa TB | M-LUUHOSO, M-THUCTHI, M-KETISO, M-TRAHOSO, M-SOTHUTU, M-PHAPLY, M-LUUKHO | `⚠ Cần kiểm tra tay` |

Bắc Lũng v44 không dùng hành động «bỏ thửa, chạy tiếp» (`skip_thua`). Bản Việt Yên dùng nó cho W-THUA-TONTAI và W-TONTAI-MOITHUA: bỏ thửa đó và chạy tiếp, nên đơn trên VBDLIS có thể thiếu thửa.

---

## 9. Mã kiểm tra dữ liệu

### Nhóm F – lỗi cấp file (chặn load toàn bộ)

| Mã | Mức | Nội dung |
|---|---|---|
| F01 | ⛔ | File .xls đời cũ |
| F02 | ⛔ | Không đọc/mở được file; không thấy hàng tiêu đề |
| F03 | ⛔ | Thiếu cột bắt buộc |
| F04 | ⛔ | File đang mở trong Excel (PermissionError) |
| F05 | ⚠ | Có cột Ngày sinh / Ngày cấp / Ngày hết hạn (app không nhập các trường này) |

### Nhóm T – lỗi cấp hồ sơ

| Mã | Mức | Nội dung |
|---|---|---|
| T01 | ⛔ | Thiếu số TB / cột Dòng có giá trị không hợp lệ |
| T02 | ⛔ | Số TB trùng ở hàng khác |
| T04 | ⛔ | Số biên nhận sai định dạng (phải 15 chữ số hoặc dạng KH …) |
| T05 | ⛔ | Số biên nhận không khớp danh sách tờ.thửa |
| T06 | ⛔ | Số biên nhận trùng với TB khác |
| T07 | ⛔ | Thiếu địa chỉ tài sản |
| T08 | ⛔ | Chưa có chủ sử dụng / chưa có thửa |
| T09 | ⛔ | Thiếu họ tên hoặc địa chỉ người nộp |
| T10 | ⛔ | Số TB phải là số |
| T11 | ⛔ | Địa chỉ tài sản quá ngắn / không có chữ |
| T12 | ⛔ | Dòng nối tiếp ghi khác giá trị 1-giá-trị-mỗi-TB |

### Nhóm C – chủ sử dụng

| Mã | Mức | Nội dung |
|---|---|---|
| C01 | ⛔ | Thiếu họ tên |
| C02 | ⛔/⚠ | Số giấy tờ sai độ dài / định dạng; ⚠ = không có số (Bắc Lũng cho phép bỏ trống) |
| C03 | ⛔ | Số giấy tờ bị lưu kiểu số (mũ) – định dạng ô phải là Văn bản |
| C04 | 🔧 | CCCD 11 chữ số – đã thêm số 0 đầu |
| C05 | ⛔ | CMND 9 số – không suy được năm sinh/giới tính, phải ghi rõ |
| C06 | ⛔ | Năm sinh không hợp lệ |
| C07 | ⛔ | Giới tính phải Nam/Nữ; bắt buộc khi không có số giấy tờ |
| C08 | ⛔ | Năm sinh / giới tính không khớp CCCD |
| C09 | ⛔ | Trùng số giấy tờ hoặc trùng họ tên mà thiếu số giấy tờ |
| C10 | ⛔ | Thiếu địa chỉ người dùng |
| C11 | ⛔ | Có phần không đọc được (sai mẫu dòng chủ) |
| C12 | ⛔ | Họ tên có chữ số / chỉ 1 chữ |
| C13 | ⛔ | Loại GT là CCCD nhưng số có 9 chữ số |
| C14 | ⛔ | Số CCCD không hợp lệ (chữ số thế kỷ cho năm sinh) |

### Nhóm D – thửa đất

| Mã | Mức | Nội dung |
|---|---|---|
| D01 | ⛔ | Thiếu số tờ/số thửa hoặc bằng 0 |
| D02 | ⛔/🔧 | Diện tích không phải số / đã chuẩn hóa dấu phân cách |
| D03 | ⛔ | Diện tích mơ hồ (không rõ hàng nghìn hay thập phân) |
| D04 | ⛔ | Thiếu MĐSD |
| D05 | 🔧 | MĐSD đất ở khác `ONT` (ODT, ONT+CLN, ODT+CLN…) → điền ONT (xã), thời hạn Lâu dài. Ghi sẵn `ONT` thì không báo D05 nhưng app vẫn tự đặt thời hạn Lâu dài và nguồn gốc đất ở |
| D06 | ⛔ | Thửa tờ.thửa ghi 2 lần trong cùng TB |
| D07 | ⛔ | Thửa tờ.thửa đã có ở TB khác |
| D08 | ⛔ | Có phần không đọc được trong dòng thửa |
| D09 | ⛔ | Diện tích phải lớn hơn 0 |
| D10 | ⛔ | MĐSD sai dạng (phải mã chữ 2–4 ký tự) |
| D11 | ⚠ | MĐSD không có trong danh mục app biết – kiểm lại |
| D12 | ⛔ | Thời hạn sai dạng (nhận: «Lâu dài», «50 năm», ngày dd/mm/yyyy) |
| D13 | ⛔ | Nguồn gốc không đọc được |

### Nhóm P – file hồ sơ quét

| Mã | Mức | Nội dung |
|---|---|---|
| P01 | ⛔ | Thiếu file: Đơn đăng ký; Thông báo (`KH ….TBXN.pdf` gộp mọi thửa, hoặc `TBT` của thửa N). Không có `TBT` nào khớp nhưng có Thông báo xác nhận `TBXN` thì không báo P01 theo thửa (DDK + TBXN là đủ). File `KH …` chưa dùng được → nhãn nói rõ: chưa gồm thửa X, hoặc các bản cùng thửa khác nội dung |
| P02 | ⛔ | Không thấy file PDF trên đĩa |
| P03 | ⛔ | Đường dẫn ≥ 260 ký tự |
| P04 | ⚠ | File TBT không thuộc bộ thửa của TB / tên file không giống; file TBT không dùng vì đã có Thông báo gộp `KH ….TBXN.pdf` |
| P05 | ⛔ | Số biên nhận trong tên file khác Số biên nhận của TB; tên `KH 2959.07498.…` ghi thửa không có trong hồ sơ (kẻo gắn nhầm hồ sơ) |
| P06 | ⚠ | File trong thư mục TB không nhận ra loại (DDK/GT/TBT) |
| P07 | ⚠ | Có nhiều file DDK đã ký – app lấy file đầu (v44 không kiểm file Giấy tờ); ngoài file `KH …` đã chọn còn file cùng loại khác (vd `… (1).pdf`); nhóm `KH …` chưa dùng được, app dùng file khác thay thế |
| P08 | ⚠ | Thư mục quét có TB không có trong Excel |
| P09 | ⚠ | File DDK chưa phải bản _signed |
| **P10** | **TẮT** | (⚠ Không có file Giấy tờ) – `KIEM_FILE_GIAY_TO = False` vì Bắc Lũng v44 không đẩy Giấy tờ lên Lưu kho |
| **P11** | **TẮT** | (⛔ Thiếu file gắn ở Tiếp nhận) – `KIEM_FILE_TIEP_NHAN = False` vì Bắc Lũng v44 không đính kèm file ở Tiếp nhận |
| P12 | ⚠ | Tên file `KH …` dài quá 200 ký tự (tính cả `.pdf`) – nên chia thành các bản tách giống hệt nhau |
| P13 | ⚠ | File `KH 2959.<mã>…` có số định danh khác `KH 2959.07498` (vd `07777` của Việt Yên) – kiểm lại tên |
| P14 | ⚠ | Có ≥ 2 thư mục `TB <số>` cùng mức đủ file cao nhất (cùng có Đơn + Thông báo, hoặc cùng thiếu; vd 2 thôn / 2 đợt) – app dùng thư mục nhận ra nhiều file hơn, ngang nữa thì thư mục gặp trước theo tên – kiểm lại |

> **Lý do P10/P11 tắt** (`validator.py`, hằng `KIEM_FILE_TIEP_NHAN` / `KIEM_FILE_GIAY_TO`): nghiệp vụ Bắc Lũng = nghiệp vụ Việt Yên — Tiếp nhận KHÔNG đính kèm file; Lưu kho chỉ đẩy Đơn đăng ký + Thông báo thửa, không đẩy Giấy tờ.

**Cột bắt buộc trong Excel:** `Số TB` · `Số biên nhận` · `Địa chỉ` · `Chủ sử dụng` · `Thửa đất`.

**Cột tuỳ chọn:** `Người nộp` · `MĐSD` · `Thời hạn` · `Nguồn gốc` · `File` · `Ghi chú`.

---

## 10. Các cửa sổ con

### 10.1 Cửa sổ «Đăng nhập VBDLIS & quản lý luồng Chrome» (LoginDialog)

(ui.py · `LoginDialog`)
- Tiêu đề: `"Đăng nhập VBDLIS & quản lý luồng Chrome"` (ui.py · `LoginDialog.__init__`)
- Kích thước: theo nội dung
- Dòng chỉ đọc (đầu): `"Số luồng: n   ·   Đăng nhập: …   ·   Phiên Chrome: <đường dẫn ngắn>"` + nút **«Đổi ở tab «Luồng & đăng nhập»…»**

**Chế độ Tự động** (LabelFrame):
- Ô «Tài khoản» / «Mật khẩu» (ẩn ký tự) / tick «Tích «lưu 24h»» / tick «Bỏ qua luồng đã ĐN»
- Nút **«① Điền mật khẩu – mọi luồng»** (mở cho các luồng đang chọn thì ghi «① Điền mật khẩu (n luồng đã chọn)»)
- Ô mã OTP + nút **«② Gửi mã cho các luồng đang chờ»**

**Chế độ Thủ công** (LabelFrame): hướng dẫn 3 bước (mở Chrome → đăng nhập → Kiểm tra)

**Danh sách luồng**: bảng grid `Luồng / Cổng / Hồ sơ / Trạng thái`; mỗi luồng có nút **«Mở Chrome»** + **«Kiểm tra»**

**Nút đáy**: **«Mở tất cả»** / **«Kiểm tra tất cả»** / nhãn «Ẩn/hiện/đóng Chrome, xếp cửa sổ: tab «Luồng & đăng nhập»» / **«Đóng bảng»**

### 10.2 Cửa sổ «Chi tiết TB» (DetailWindow)

(ui.py · `DetailWindow`) – Tiêu đề: `"Chi tiết TB {n}"`, kích thước 980×600, min 760×460

- Đầu: nhãn `TB {n}`, nhãn trạng thái màu, nút **«◀ TB trước»** / **«TB sau ▶»**, phím ◄ ►
- Thanh 6 bước Stepper; nhãn bước hiện tại
- Notebook 5 tab:
  - **Tổng quát [⛔n]**: grid KV (Số biên nhận / Địa chỉ tài sản / Người nộp / Luồng · thời điểm / Ghi chú Excel), nút «🖼 Mở ảnh chụp lúc lỗi» (chỉ hiện khi có ảnh), bảng `Lỗi & cảnh báo` (Mức / Mã / Ở đâu / Nội dung)
  - **Chủ sử dụng (n) [⛔n ⚠n]**: bảng chủ + bảng lỗi
  - **Thửa đất (n) [⛔n ⚠n]**: bảng thửa + bảng lỗi
  - **Giấy tờ quét (n) [⛔n ⚠n]**: nhãn tóm tắt file, nút «📂 Mở thư mục TB», bảng file, bảng lỗi
  - **Nhật ký TB**: Text box dòng nhật ký có chuỗi `"TB {n}"`

### 10.3 Cửa sổ «Sửa dữ liệu» (DataEditor)

(ui.py · `DataEditor`) – Tiêu đề: `"Sửa dữ liệu – {tên file}"` (dấu ● khi chưa lưu), kích thước 1180×620

Mở cửa sổ (ui.py · `App.open_editor`): đang chạy → báo «Dừng chạy trước khi sửa dữ liệu.» và không mở; chưa nạp file Excel / CSV → hỏi «Tạo file dữ liệu mới? (Không = chọn file có sẵn)».

- Nhãn trên: đường dẫn ngắn + loại dữ liệu (dạng dọc / 1 TB 1 dòng)
- Ô lọc «Lọc TB / chữ:» (bên phải)
- Thanh nút: **«➕ Thêm TB mới»** / **«➕ Thêm dòng»** / **«✎ Sửa dòng»** / **«🗑 Xoá dòng»** / **«🗑 Xoá cả TB»** / **«📥 Nạp thêm CSV / Excel…»** + **«💾 Lưu & kiểm tra lại»**
- Bảng: cột `# (Hàng)` + mọi cột file; bấm đúp / Enter → mở RowDialog; Delete → xóa dòng
- Màu nền dòng: xanh nhạt = mới thêm (tag `new`); vàng nhạt = đã sửa (tag `edit`); in đậm = dòng đầu TB (tag `first`)
- Lưu có sao lưu tự động vào `<data_dir>\sao-luu\`, giữ tối đa 30 bản cho mỗi file

### 10.4 Cửa sổ «Dò số biên nhận» (SbnDialog)

(ui.py · `SbnDialog`) – Tiêu đề: `"Dò số biên nhận trên VBDLIS (chỉ đọc)"`, kích thước 1120×580

- Bảng: cột `TB / Họ tên (chủ / người nộp) / Kết quả / Số biên nhận / Bước trên VBDLIS / Ghi chú`
- Bấm đúp / Enter dòng → menu chọn số biên nhận (các ứng viên có điểm) + «Nhập tay số biên nhận…» + «Bỏ chọn (để trống)»
- Tick «Ghi cả vào cột «Số biên nhận» của file dữ liệu (ô trống, có sao lưu)»
- Nút **«✓ Ghi số đã chọn»** / **«Huỷ»**

### 10.5 Cửa sổ «Chạy ở màn hình đang mở» (run_here_ui)

(ui.py · `App.run_here_ui`, chạy trên luồng nền)
- Chỉ bật ở chế độ Thật, không đang chạy, đã nạp dữ liệu
- Nếu nhiều luồng: hỏi số luồng bằng simpledialog
- Đọc CHỈ ĐỌC màn hình Chrome hiện tại (`SCR_detect`), nhận TB, hỏi lại bằng messagebox, chạy đúng bước đó (theo biến thể `tn / cv / kq / tra / ds`)

### 10.6 Hộp xác nhận chạy THẬT (_confirm_real)

(ui.py · `App._confirm_real`) – Hiện khi chế độ Thật + không chạy thử
- Tiêu đề: `"Xác nhận chạy THẬT"`, icon warning, default = No
- Nội dung: danh sách TB sẽ Tiếp nhận mới / mở lại / Nhập đơn / giai đoạn 3; TB ⏸ hoãn; TB chờ dò SBN; TB thiếu giai đoạn

### 10.7 Hộp «Đã kiểm tay» (_mark_checked)

(ui.py · `App._mark_checked`)
- Tiêu đề: `"Đã kiểm tay"`
- Hỏi: «TB {n}: bạn đã mở VBDLIS và thấy bước «{bước}» ĐÃ thực hiện xong?»
- Giải thích lượt sau làm gì (nếu là ◐)

### 10.8 Cầu dao lỗi liên tiếp (_show_breaker)

(ui.py · `App._show_breaker`) – messagebox showinfo
- Tiêu đề: `"Cầu dao lỗi liên tiếp"`
- Nội dung: giải thích W-5TB-LIEN + số TB lỗi liền từng luồng lượt này

### 10.9 Dùng hồ sơ Chrome có sẵn (ChromeProfileDialog)

(ui.py · `ChromeProfileDialog`)
- Tiêu đề: `"Dùng hồ sơ Chrome có sẵn cho 1 luồng"`
- Bảng: cột `Thư mục / Tên hồ sơ / Tài khoản Google`
- Spinbox chọn luồng nhận + nút **«✓ Chép»** / **«Huỷ»**

---

## 11. Nút nào bấm được lúc nào

| Nút | Chưa nạp file | Đã nạp, không chạy | Đang chạy | Ghi chú |
|---|---|---|---|---|
| ▶ Chạy | Mờ | Bật (nếu đủ điều kiện) | Mờ | Chế độ Thật + không chạy thử → hỏi xác nhận trước |
| ‖ Tạm dừng | Mờ | Mờ | Bật | Đổi thành «▶ Chạy tiếp» khi đang tạm dừng |
| ■ Dừng an toàn | Mờ | Mờ | Bật | Đổi thành «… đang dừng» khi đang xử lý |
| Chọn file… | Bật | Bật | Mờ | |
| Kiểm tra | Bật (nếu có file) | Bật | Mờ | |
| ✎ Sửa dữ liệu | Bật (hỏi tạo file mới hay chọn file có sẵn) | Bật | Bật (bấm thì báo «Dừng chạy trước khi sửa dữ liệu.») | Ctrl+E |
| 3 ô giai đoạn | Bật | Bật | Mờ | Ô «3. Hoàn tất & trả hồ sơ» hiện mờ khi chưa gán thư mục Thông báo (vẫn bấm được → chọn thư mục) |
| Chạy thử / Ẩn Chrome | Bật | Bật | Mờ | |
| Lưu cài đặt | Bật | Bật | Mờ | |
| Xuất …_ketqua | Mờ | Bật | Mờ | |
| + Thêm luồng | Bật | Bật (nếu <32) | Mờ | |
| − Bớt luồng | Bật (nếu >1) | Bật | Mờ | |
| » Chạy lại lỗi kỹ thuật (n) | — | Chỉ hiện khi có TB lỗi K- (n = số TB) | Mờ | |
| Đăng nhập… | Bật | Bật | Bật | Mở LoginDialog, luôn bấm được |

---

## 12. Thanh menu

### Menu «Tệp»

| Mục | Phím tắt | Hành động |
|---|---|---|
| Chọn file Excel… | Ctrl+O | Chọn file |
| Chọn thư mục Thông báo (file ký số)… | — | Chọn thư mục TB |
| Kiểm tra / Nạp lại | — | Nạp lại file đang có |
| Sửa dữ liệu… | Ctrl+E | Mở DataEditor |
| Tạo file dữ liệu mới (Excel / CSV)… | — | Tạo file trống dạng dọc |
| Tạo file Excel mẫu (dữ liệu giả)… | — | Tạo mẫu dữ liệu giả |
| Mở thư mục dữ liệu app | — | Mở `<data_dir>` |
| Mở file nhật ký | — | Mở file log |
| Quên tiến độ của file đang nạp… | — | Xóa StateStore (hỏi xác nhận) |
| Thoát | — | Đóng app |

### Menu «Chạy»

| Mục | Phím tắt | Hành động |
|---|---|---|
| Chạy | F5 | Bắt đầu chạy |
| Tạm dừng / Chạy tiếp | — | toggle pause |
| Dừng an toàn | — | stop |
| Chạy ở màn hình đang mở trên Chrome (chạy lẻ 1 bước)… | — | run_here_ui |
| Dò số biên nhận trên VBDLIS (chỉ đọc)… | — | SbnDialog |
| Đặt trạng thái (TB đã tick, hoặc TB đang chọn) | — | submenu 6 mục |

### Menu «Xem»

| Mục | Phím tắt | Hành động |
|---|---|---|
| Nhật ký chạy | — | LogWindow |
| Chi tiết TB… | Enter | DetailWindow |
| Đăng nhập… | — | LoginDialog |
| Luồng & đăng nhập | — | chuyển tab «Luồng & đăng nhập» |
| Cài đặt | — | chuyển tab Cài đặt |

### Menu «Nâng cao»

| Mục | Hành động |
|---|---|
| Dùng hồ sơ Chrome có sẵn cho 1 luồng… | ChromeProfileDialog |
| Cầu dao lỗi liên tiếp (W-5TB-LIEN)… | _show_breaker |

---

## 13. File kết quả xuất ra

- **Tên file**: `<tên_file>_ketqua_<YYYYmmdd_HHMMSS>.xlsx`, cùng thư mục với file Excel nguồn (file gốc không bị sửa)
- **Xuất riêng lỗi** (nút «Xuất TB lỗi…» ở hộp «2. Dữ liệu»): `<tên_file>_loi_<YYYYmmdd_HHMMSS>.xlsx`, cũng cùng thư mục file nguồn
- **7 cột thêm** vào bên phải sheet dữ liệu gốc: `Trạng thái · Bước · Lỗi · Cảnh báo · Thời điểm · Luồng · Ảnh lỗi`; ô «Ảnh lỗi» là liên kết mở ảnh chụp màn hình lúc lỗi
- Nếu ô **Số biên nhận** còn trống: app ghi số VBDLIS vừa cấp vào đó
- Dòng tô màu theo Trạng thái (kể cả dòng nối tiếp):

| Trạng thái | Màu nền |
|---|---|
| ✓ | #C6EFCE (xanh lá) |
| ◐ / ○ | #FFEB9C (vàng) |
| ◇ | #DDEBF7 (xanh dương) |
| ✗ | #FFC7CE (đỏ) |
| ⚠ | #F8CBAD (cam) |

- **Sheet Tổng hợp**: Phần 1 – `Trạng thái · Số TB`; Phần 2 – `Mã lỗi · Số lần`; thêm lỗi cấp file
- **Sheet «Kiểm tra dữ liệu»** (file lỗi riêng): cột `Mã · Mức · Số TB · Hàng Excel · Vị trí · Nội dung`; tô màu ô Mức theo mức lỗi

---

## 14. Dữ liệu lưu trên máy

Tất cả nằm ở `%LOCALAPPDATA%\VbdlisAuto\` (hoặc `VBDLIS_AUTO_HOME`):

| Thư mục / file | Nội dung |
|---|---|
| `profiles\wN` | Hồ sơ Chrome từng luồng (w1, w2, …); giữ phiên đăng nhập; có thể đổi chỗ qua `profiles_dir` |
| `state\` | Tiến độ theo từng file Excel (SHA1 đường dẫn tuyệt đối); chỉ lưu số TB, trạng thái, bước, mã lỗi, mốc thời gian – **không lưu họ tên / số giấy tờ** |
| `logs\` | Nhật ký theo ngày (`app_YYYYMMDD.log`); danh sách hồ sơ đọc được khi «Dò số biên nhận» (`ds-ho-so-vbdlis-<giờ>.json`) |
| `anh-loi\` | Ảnh chụp màn hình khi có lỗi |
| `sao-luu\` | Bản sao lưu tự động khi lưu qua DataEditor (tối đa 30 bản mỗi file) |
| `settings.json` | Cài đặt (tab Cài đặt); không lưu mật khẩu, mã OTP |

Cổng DevTools: BASE_PORT = 9221; luồng N dùng cổng 9221+N (cổng 9222…9253 cho 32 luồng).

---

## 15. Gợi ý khi dựng thiết kế mới

- Giữ **một nguồn sự thật** về trạng thái TB, dùng chung cho bảng Excel, các tab, bảng luồng và file xuất. Ký hiệu ○ ◐ ✓ ◇ ✗ ⚠ dùng thống nhất ở mọi nơi.
- Nút **▶ Chạy** phải luôn có **dòng lý do** khi bị khóa. Người dùng cần biết tại sao không chạy được.
- Cảnh báo «1 luồng = 1 tab VBDLIS» nên luôn hiện ở cửa sổ đăng nhập. Trạng thái `tabs` cần nổi bật (đỏ).
- Khi đang chạy: khóa toàn bộ hộp «3. Chạy» và «2. Dữ liệu». Chỉ để «‖ Tạm dừng» và «■ Dừng an toàn».
- Thanh 4 bước + dòng «Tiếp theo» giúp người dùng mới biết làm gì tiếp theo; giữ nguyên hoặc cải thiện thêm.
- Hộp «Hồ sơ đang chọn» là điểm kiểm soát thủ công từng TB: combobox trạng thái + nút «→ TB chưa xong» cần dễ nhìn.
- TB `⚠ Cần kiểm tra tay` không thể tự chạy lại; giao diện cần chỉ rõ cách mở khóa (chuột phải → «Đã kiểm»).
- Chế độ Thật yêu cầu hộp xác nhận trước khi chạy (không chạy thử). Nhãn `l_mode` ở đáy màu đỏ khi chạy thật.
- Chip lọc bảng giúp tập trung vào nhóm TB cần xử lý (vd. «Cần kiểm tra tay» hoặc «Lỗi lúc chạy»).
- CAPTCHA slider là mã người dùng viết riêng (`sider-captcha-solver`): app thử tự động trước, nếu không được thì đưa Chrome lên để người dùng giải tay. Khi CAPTCHA còn hiện hoặc chưa đọc được trang, luồng tiếp tục chờ. Nút «Tiếp tục» yêu cầu kiểm tra lại ngay. Chỉ nhập tiếp khi trang đã sẵn sàng và CAPTCHA đã biến mất.
