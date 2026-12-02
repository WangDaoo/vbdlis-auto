# VBDLIS Auto — bản thử Python + tkinter

Ứng dụng Windows mở bên ngoài trình duyệt. Việc của nó:
1. Nạp file Excel hồ sơ (mỗi TB một dòng) và kiểm tra dữ liệu.
2. Lưu phiên đăng nhập VBDLIS cho từng luồng. Đăng nhập chỉ làm một lần, có mã Google Authenticator.
3. Chạy nhiều hồ sơ cùng lúc. Mỗi luồng là một Chrome riêng, trạng thái cập nhật realtime trên cửa sổ.

> **Tình trạng:** các bước nhập liệu trên trang VBDLIS **chưa được port** sang Python.
> - Chế độ **Mô phỏng** chạy đủ cả luồng: hàng đợi, nhiều luồng, lỗi giả, thử lại, khóa ⚠, tiến độ và xuất file.
> - Chế độ **Thật** hiện mới làm được **Đăng nhập / Kiểm tra phiên**, nên nút Chạy bị khóa.
> - Muốn nhập thật thì tạm thời vẫn dùng tiện ích Chrome `08_VBDLIS_DIEN_NHANH`.

Bản thiết kế đầy đủ (viết cho Việt Yên, phần chung vẫn đúng) nằm ở [../../viet-yen/README.md](../../viet-yen/README.md): §2 (tab/hồ sơ), §5 (mã kiểm tra), §7 (nhiều luồng), §8 (chính sách lỗi) và §10 (đăng nhập).

## Chạy file .exe (không cần cài Python)

Bấm đúp vào `dist\VbdlisAuto-BacLung.exe`. Có thể kéo thả một file `.xlsx` lên exe để nạp sẵn file đó.

- Lần đầu mở mất vài giây, vì exe một-file phải tự giải nén trước khi chạy.
- Windows SmartScreen có thể cảnh báo, vì exe chưa được ký số. Bấm **More info → Run anyway**.
- Dữ liệu (profiles, logs, state, settings) vẫn nằm ở `%LOCALAPPDATA%\VbdlisAuto\`, giống khi chạy bằng Python.
- Máy vẫn cần cài sẵn Google Chrome.

Muốn build lại sau khi sửa mã, chạy lệnh sau (cần `pip install pyinstaller openpyxl selenium`):

```powershell
cd "D:\Phường Việt Yên\10_VBDLIS_WINFORM_SELENIUM\app_python"; .\build_exe.ps1
```

## Cài và chạy bằng Python

Cần Python 3.11 trở lên (có sẵn tkinter) và Google Chrome.

```powershell
pip install openpyxl selenium
```

```powershell
cd "D:\Phường Việt Yên\10_VBDLIS_WINFORM_SELENIUM\app_python"; python -m vbdlis_auto
```

Có thể nạp sẵn một file ngay khi mở: `python -m vbdlis_auto "D:\đường\dẫn\file.xlsx"`.

Kiểm thử lõi (không cần Chrome, không vào trang thật):

```powershell
cd "D:\Phường Việt Yên\10_VBDLIS_WINFORM_SELENIUM\app_python"; python -m unittest -v
```

## Bố cục cửa sổ

Một màn hình, đọc từ trên xuống: **chọn file → gán thư mục → bấm CHẠY HẾT → xem tiến độ → xem dữ liệu**.

```
┌ VBDLIS Auto ─────────────────────────── [MÔ PHỎNG] Đăng nhập: ● L1 ● L2   [Cài đặt] ≡ ┐
│ 1 File Excel    [ …\mau.xlsx          ] [Chọn…] [Nạp lại]  ▲ 4 TB đọc được …  ┌──────────┐│
│ 2 Thư mục quét  [ …\18 TH             ] [Chọn…] [Bỏ]       3/4 TB đủ file    │► CHẠY HẾT││
│                                                                             └──────────┘│
├─ TIẾN ĐỘ ───────────────────────────────────────────────────────────────────────────────┤
│ 2 / 4 TB  đã xử lý lượt này                                  50% · còn khoảng 1 phút   │
│ [████████████░░░░░░░░░░░]                                                               │
│ [√ Xong] [● Dở dang] [► Đang chạy] [○ Chưa chạy] [× Lỗi] [▲ Kiểm tay]  ← bấm để lọc bảng │
│ L1  TB 9101  √Tiếp nhận √Chuyển CV √Nhập đơn √Chuyển LĐ √Hồ sơ quét ►Trả hồ sơ          │
│ L2  TB 9102  …                                                                          │
├─ CHỜ BẠN (chỉ hiện khi cần) ─ vd «1 TB sai/thiếu dữ liệu sẽ bị bỏ qua…»        [Xem TB lỗi] ┤
├─ DỮ LIỆU EXCEL ─ [Tất cả] [Cần xem] [tìm…]                    [Chi tiết TB] [↓ Xuất kết quả] ┤
│ TB │ Tiến độ │ Trạng thái │ Số biên nhận │ Chủ sử dụng │ Thửa │ Địa chỉ │ Vấn đề         │
│ (tô màu theo trạng thái; bấm đúp / Enter để mở chi tiết TB)                             │
└─ thanh dưới: dòng nhật ký mới nhất ────────────────────────────────────── [Nhật ký] ────┘
```

- **Bước 1 – File Excel:** nạp xong là kiểm tra ngay. Dòng chữ bên cạnh tóm tắt số TB đọc được, số TB lỗi dữ liệu sẽ bỏ qua.
- **Bước 2 – Thư mục quét** (không bắt buộc): thư mục chứa các thư mục con `TB <số>` (tìm sâu tối đa 3 tầng). Mỗi thư mục có PDF tên `…DDK.pdf` và `…TBXN.pdf`. Có gán thư mục thì chạy tới **Trả hồ sơ**; không gán thì dừng ở **Chuyển LĐ**.
- **► CHẠY HẾT:** chạy các bước còn thiếu của mọi TB; khi đang chạy, nút đổi thành **■ DỪNG** và có link **Tạm dừng** bên dưới. Nút xám kèm lý do khi chưa chạy được (chưa có file, lỗi cấp file, mọi TB đều lỗi, chưa đăng nhập…).
- **Ô vuông theo trạng thái:** bấm một ô để lọc bảng dưới; bấm lại để bỏ lọc.
- **Mỗi luồng một dòng:** TB đang làm và 6 bước (xanh lá = xong, xanh dương = đang làm, đỏ = lỗi).
- **Dải «Chờ bạn»:** chỉ hiện khi có việc cho bạn (luồng lỗi phiên, TB cần kiểm tra tay, đang tạm dừng) hoặc để báo số TB lỗi dữ liệu sẽ bị bỏ qua.
- **Chi tiết TB** (bấm đúp một dòng): cửa sổ riêng với các tab *Tổng quát · Chủ sử dụng · Thửa đất · Giấy tờ quét · Nhật ký TB*, nút **◄ TB trước / TB sau ►**, và nút mở thư mục TB.
- **Cài đặt:** số luồng, chế độ Mô phỏng/Thật, chạy thử… (khóa lúc đang chạy). Không còn ô chọn giai đoạn: công đoạn tự xác định theo trạng thái từng TB.
- **Menu ≡:** tạo file Excel mẫu, mở nhật ký, mở thư mục dữ liệu, quên tiến độ của file.

Các mức thông báo (cột «Vấn đề» và chi tiết TB):
- × **Lỗi cứng** (⛔ trong file kết quả): TB bị bỏ qua, không nhập.
- ≈ **Tự sửa** (🔧): app tự chuẩn hóa.
- ▲ **Cảnh báo** (⚠).

> Tk trên Windows vẽ hỏng phần lớn emoji/ký hiệu, nên giao diện thay bằng ký hiệu an toàn (√ × ▲ ● ○ ► ≈). File kết quả và nhật ký vẫn giữ ký hiệu gốc.

**Dữ liệu lỗi thì bỏ luôn:** mọi cột Excel được kiểm tra khi nạp file (số TB, số biên nhận, địa chỉ, chủ sử dụng, người nộp, thửa, MĐSD, thời hạn, nguồn gốc, dòng nối tiếp ghi khác dòng đầu…). TB có lỗi cứng hiện «✗ Bỏ qua (lỗi Excel)», không được mở trên VBDLIS; app chỉ nhập các TB đủ dữ liệu. Muốn nhập cả TB đó thì sửa Excel rồi bấm **Nạp lại**. Danh sách mã kiểm tra: [../../viet-yen/README.md §5](../../viet-yen/README.md).

Sơ đồ mọi trường hợp thiếu / sai dữ liệu: [../SO_DO_TRUONG_HOP.md](../SO_DO_TRUONG_HOP.md).

## Đăng nhập một lần cho mỗi luồng

**Tự đăng nhập hàng loạt** (từ v0.2.0): bấm **Tự đăng nhập tất cả (mật khẩu + mã)…**, điền tài khoản / mật khẩu một lần cho mọi luồng, rồi gõ một mã Google Authenticator để gửi chung cho các luồng đang chờ mã; app tích «lưu 24h». Mật khẩu và mã chỉ nằm trong bộ nhớ. Gặp captcha thì luồng dừng và hiện cửa sổ để làm tay. Tóm tắt toàn bộ dự án: [../TOM_TAT_DU_AN.md](../TOM_TAT_DU_AN.md).

Đăng nhập tay từng luồng:

1. Bấm **Đăng nhập / kiểm tra phiên…** rồi bấm **Mở Chrome** ở từng luồng.
   - App mở Chrome *thường*, không có cờ tự động hóa.
   - Mỗi luồng dùng một thư mục hồ sơ riêng `%LOCALAPPDATA%\VbdlisAuto\profiles\wN` và cổng DevTools `9221+N`.
2. Trong cửa sổ Chrome đó, bạn tự gõ mật khẩu và mã **Google Authenticator**. App **không** lưu mật khẩu hay mã OTP.
3. Bấm **Kiểm tra**.
   - App gắn Selenium vào Chrome đang mở và đọc tên tài khoản ở đầu trang (vd `abcct123`, `bgi.xxx`).
   - Nếu có ô *Tài khoản chuyên viên* ở tab Cài đặt, app so tên đọc được với ô đó.
4. Phiên nằm trong hồ sơ Chrome của luồng đó. Lần sau mở app, phiên vẫn còn cho tới khi VBDLIS tự cho hết hạn.

Quy tắc bắt buộc:
- **Một luồng chỉ có đúng một tab VBDLIS.** Hai tab chung một hồ sơ sẽ bị văng (README §2). Ô trạng thái báo đỏ khi thấy từ 2 tab trở lên.
- Không chép cookie giữa các luồng. Luồng nào cũng phải tự đăng nhập.
- Lần đầu bấm **Kiểm tra**, app hỏi trước khi để Selenium tự tải chromedriver chính thức (khoảng 10 MB). Nếu muốn tự tải, chỉ đường dẫn chromedriver ở tab Cài đặt.
- **Ẩn** chỉ đưa cửa sổ Chrome ra ngoài màn hình, không tắt Chrome, nên phiên vẫn giữ.

## Chế độ nhẹ (tăng tốc trang VBDLIS)

Bật ở **Cài đặt → Tăng tốc trang VBDLIS**. Có hiệu lực từ lần mở Chrome / chạy tiếp theo.

- **Không tải ảnh**: Chrome luồng mở với cờ `--blink-settings=imagesEnabled=false`.
- **Không tải theo mẫu địa chỉ** (ô *Không tải*): mặc định là ảnh, font, Google Analytics. App gửi lệnh
  `Network.setBlockedURLs` qua DevTools khi gắn Selenium.
  - App **tự bỏ** mẫu nguy hiểm: `*`, `*.js`, `*.css`, `*.json`, `*.aspx`, mẫu có `/api`. Chặn những thứ đó sẽ làm hỏng form VBDLIS.
- **Ẩn khối** (ô *Ẩn khối*, bộ chọn CSS cách nhau bởi dấu phẩy, ví dụ `#map, .footer`):
  - App chèn `display:none !important`, nên khối chỉ bị **ẩn**, không bị xóa. Nút và ô nhập liệu vẫn nguyên.
  - Không nhận `body`, `html`, `form`, `*`.
- **Không chờ trang tải hết**: Selenium dùng `page_load_strategy = eager`.
- Bật lỗi thì app ghi vào nhật ký và chạy bình thường. Giao diện trang lạ thì tắt ô này.
- Cách tìm khối nặng: trên Chrome của luồng, bấm F12 → Network, tải lại trang, sắp theo *Size* / *Time*.
  Chỉ điền mẫu cho ảnh, bản đồ, font. Không điền file `.js` / `.css` / API.

## Chạy nhiều luồng

- Chọn số luồng từ 1 đến 32. Các luồng lấy TB từ một hàng đợi chung, mỗi luồng làm một TB tại một thời điểm.
- **Công đoạn tự xác định** (không còn ô chọn giai đoạn): mỗi TB làm tiếp đúng phần còn lại theo trạng thái:
  - ○ Chưa làm → A: Tiếp nhận → ○ → B: Nhập đơn → chuyển Lãnh đạo → ◐, rồi **dừng chờ Lãnh đạo ký** (cùng lượt không làm 5 tác vụ).
  - ◐ → C: 5 tác vụ → Kết ISO → Trả hồ sơ → ✓ (cần gán thư mục TB). Chưa thấy hồ sơ ở «Xử lý công việc» → `W-CHOHOSO-LD`, giữ ◐, lượt sau thử lại.
  - ⏸ Tạm hoãn / ✓ Xong → không chạy.
- **Ô «Hồ sơ đang chọn»** (thanh bên phải, như ô Trạng thái của tiện ích): xem và sửa trạng thái TB đang chọn
  (○ Chưa làm · ○ Đã tiếp nhận · ◐ Đã chuyển LĐ · ✓ Xong · ⏸ Tạm hoãn · ↺ Làm lại từ Tiếp nhận). Chỉ đổi tiến độ app ghi,
  không bấm gì trên VBDLIS. Nhiều TB: tick rồi chuột phải ▸ Đặt trạng thái (hoặc menu Chạy).
  **TB đã làm tay trên VBDLIS phải đặt ○/◐ trước khi chạy**, nếu không app Tiếp nhận MỚI → hồ sơ TRÙNG.
- **Chạy thử** (mặc định bật): dừng ngay trước nút ⚠ không hoàn tác được đầu tiên → ◇.
- **Nút ⚠** (Lưu, Thực thi, Kết ISO, Trả hồ sơ):
  - Trước khi bấm, app ghi mốc `bam`; khi thấy trang xác nhận thì ghi `xacnhan`.
  - Nếu có lỗi sau khi đã bấm, TB chuyển sang **⚠ Cần kiểm tra tay** và các lượt sau không tự chạy lại TB đó.
- **Khi gặp lỗi:**
  - Cảnh báo: ghi lại rồi chạy tiếp.
  - Hết thời gian chờ: thử lại tối đa 2 lần.
  - Lỗi khác: bỏ TB đó, chuyển sang TB khác.
  - Mất phiên đăng nhập hoặc Chrome sập: dừng luồng đó và trả TB về hàng đợi cho luồng khác.
  - 5 TB lỗi liên tiếp: dừng luồng (circuit breaker).
- **Tiến độ** lưu theo từng file Excel ở `%LOCALAPPDATA%\VbdlisAuto\state\`. Chỉ lưu số TB, trạng thái, bước và mã lỗi, không lưu tên hay số giấy tờ. Lần chạy sau bỏ qua TB đã xong.
- **Xuất file kết quả**: tạo bản sao file gốc, thêm 7 cột Trạng thái | Bước | Lỗi | Cảnh báo | Thời điểm | Luồng | Ảnh lỗi và sheet *Tổng hợp*.

## Cấu trúc mã

| File | Vai trò |
|---|---|
| `vbdlis_auto/ui.py` | Giao diện tkinter. Chỉ luồng chính đụng widget; sự kiện từ luồng chạy đọc qua `after(150)` |
| `vbdlis_auto/engine.py` | Hàng đợi, các luồng, thử lại, khóa ⚠, tạm dừng/dừng. Có `DemoRunner` (mô phỏng) và `RealRunner` (gắn Chrome; bước nhập chưa port) |
| `vbdlis_auto/chrome.py` | Mở Chrome theo luồng, đọc trạng thái qua DevTools, gắn Selenium, kiểm tra đăng nhập, ẩn/hiện |
| `vbdlis_auto/excel_io.py` | Đọc `.xlsx` / `.csv`, xuất file kết quả |
| `vbdlis_auto/parsing.py`, `validator.py` | Tách ô chủ/thửa/file; chạy các mã kiểm tra F/T/C/D/P |
| `vbdlis_auto/catalog.py` | Bảng mã lỗi lúc chạy, lấy từ danh sách lỗi của tiện ích Chrome |
| `vbdlis_auto/state.py`, `config.py` | Tiến độ bền vững; cài đặt `settings.json` |
| `vbdlis_auto/tao_file_mau.py` | Tạo `mau_dung.xlsx` / `mau_co_loi.xlsx` (dữ liệu giả, TB 9101–9104) |

Dữ liệu của app nằm ở `%LOCALAPPDATA%\VbdlisAuto\`: profiles, logs, anh-loi, state và settings.json. Có thể đổi chỗ bằng biến môi trường `VBDLIS_AUTO_HOME`.

## Việc tiếp theo

1. Port các bước giai đoạn A sang `RealRunner.do`, lấy từ `page-setter.js` và `08_VBDLIS_DIEN_NHANH`.
   - Thử trên một hồ sơ, bật Chạy thử.
   - Sau đó mới mở khóa chế độ Thật.
2. Port giai đoạn B, rồi C.
3. Đã có `.exe` (PyInstaller). Nếu cần, chuyển sang WinForms theo README §11–12.
