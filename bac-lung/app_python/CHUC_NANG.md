# VBDLIS Auto: tóm tắt chức năng để dựng thiết kế giao diện

Tài liệu này liệt kê **mọi chức năng, vùng màn hình, nút, trạng thái và thông báo** của bản thử hiện tại (Python + tkinter, `dist\VbdlisAuto-BacLung.exe`). Mục đích là để vẽ lại giao diện, ví dụ bằng WinForms hay Figma, mà không phải đọc mã.

Các tài liệu liên quan:
- Thiết kế kỹ thuật đầy đủ (viết cho Việt Yên, phần chung vẫn đúng): [../../viet-yen/README.md](../../viet-yen/README.md)
- Cách cài và chạy: [README.md](README.md)

> **Bố cục đã đổi (26/11/2026).** Mục 2–4, 6 và 8 dưới đây tả bố cục cũ (tab trên, cột phải, vùng thông báo dưới).
> Bố cục mới là **một màn hình đi từ trên xuống**: chọn file Excel → gán thư mục quét → **► CHẠY HẾT** → khối tiến độ
> (thanh %, 6 ô trạng thái bấm để lọc, mỗi luồng một dòng 6 bước) → dải «Chờ bạn» khi cần → bảng dữ liệu Excel.
> Nội dung các tab cũ chuyển vào cửa sổ **Chi tiết TB** (bấm đúp một dòng); Cài đặt và Nhật ký thành cửa sổ riêng.
> Xem [README.md – Bố cục cửa sổ](README.md#bố-cục-cửa-sổ). Chức năng (mục 1), trạng thái (7), luồng chạy (9),
> mã kiểm tra (10), file kết quả (11) và dữ liệu lưu (12) vẫn đúng; bổ sung mã **P05** (số biên nhận trong tên file
> không khớp TB) và **P08** (thư mục quét có TB không nằm trong Excel).

---

## 1. Ứng dụng làm gì

| # | Chức năng | Ghi chú |
|---|---|---|
| 1 | Nạp file Excel hồ sơ (`.xlsx` / `.csv`), mỗi TB một dòng | Có thể kéo thả file lên `.exe` |
| 2 | Kiểm tra dữ liệu trước khi chạy | Ba mức: ⛔ lỗi cứng / ✎ tự sửa / ⚠ cảnh báo |
| 3 | Xem dữ liệu từng TB theo các tab, giống các trang nhập trên VBDLIS | Biên nhận, Chủ sử dụng, Thửa đất, Giấy tờ |
| 4 | Đăng nhập VBDLIS **một lần cho mỗi luồng** | Người dùng tự gõ mật khẩu và mã Google Authenticator. App **không lưu** mật khẩu hay mã OTP |
| 5 | Chạy nhiều hồ sơ cùng lúc, 1–4 luồng | Mỗi luồng là một Chrome riêng, với hồ sơ Chrome và cổng riêng |
| 6 | Cập nhật trạng thái realtime | Bảng TB, bảng luồng, thanh tiến độ, nhật ký |
| 7 | Tạm dừng, chạy tiếp, dừng | |
| 8 | Nhớ tiến độ theo từng file | Lần sau bỏ qua TB đã xong và khóa TB cần kiểm tra tay |
| 9 | Xuất file kết quả `.xlsx` | Thêm cột trạng thái, tô màu và thêm sheet *Tổng hợp* |
| 10 | Chế độ **Mô phỏng** | Chạy đủ cả luồng với lỗi giả, không vào trang thật |

> **Giới hạn hiện tại:** chế độ **Thật** mới có *Đăng nhập / Kiểm tra phiên*. Các bước nhập liệu chưa port sang Python, nên nút Chạy bị khóa ở chế độ Thật.

---

## 2. Bố cục cửa sổ chính

```
┌──────────────────────── VÙNG TRÊN (≈40% chiều cao) ────────────────────────┬─ CỘT PHẢI (≈290px) ─┐
│ [Tổng quan] [Biên nhận] [Chủ sử dụng] [Thửa đất] [Giấy tờ] [Cài đặt]       │ ▣ Phiên đăng nhập    │
│ ┌──────────────────────────────────────────────────────────────────────┐   │ ▣ Dữ liệu            │
│ │ 4 ô nhỏ │ Bảng lớn 1 │ 3 ô nhỏ │ Bảng lớn 2   (nội dung theo tab)    │   │ ▣ Chạy               │
│ └──────────────────────────────────────────────────────────────────────┘   │ ▣ Điều khiển         │
│                                                                            │ ▣ Kết quả (đáy cột)  │
├──────────────────────── BẢNG DỮ LIỆU EXCEL (≈35%) ─────────────────────────┴──────────────────────┤
│ Mỗi TB một dòng; tô màu theo trạng thái; chọn dòng → các tab phía trên hiện TB đó                │
├──────────────────────── VÙNG THÔNG BÁO (≈25%) ───────────────────────────────────────────────────┤
│ [Thông báo lỗi] [Nhật ký chạy]                                                                   │
└──────────────────────────────────────────────────────────────────────────────────────────────────┘
```

- Các vùng trên, giữa và dưới kéo được để đổi chiều cao (PanedWindow).
- Tiêu đề cửa sổ: `VBDLIS Auto – <tên file đang nạp>`.

---

## 3. Vùng trên: các tab dữ liệu

Mọi tab dữ liệu có **cùng một khuôn**, gồm 4 khối xếp từ trên xuống:

1. **4 ô nhỏ**: nhãn và giá trị, chỉ đọc.
2. **Bảng lớn 1**: dữ liệu chính.
3. **3 ô nhỏ**: tóm tắt hoặc đếm.
4. **Bảng lớn 2**: kiểm tra hoặc lỗi.

Trong bảng lỗi, chữ có màu theo mức:
- ⛔ đỏ `#b00020`
- ✎ xanh dương `#1f5fa8`
- ⚠ nâu cam `#9a5b00`

Tab Tổng quan hiện số liệu của cả file. Các tab còn lại hiện **TB đang chọn** ở bảng Excel bên dưới.

### 3.1 Tab «Tổng quan» (cả file)
| Khối | Nội dung |
|---|---|
| 4 ô nhỏ | File · Sheet · Hàng tiêu đề · Số TB |
| Bảng 1: *Thống kê trạng thái* | Cột: Trạng thái \| Số TB |
| 3 ô nhỏ | ⛔ Lỗi cứng · ✎ Tự sửa · ⚠ Cảnh báo (đếm toàn file) |
| Bảng 2: *Các luồng (realtime)* | Cột: Luồng \| Trạng thái \| Đang làm (số TB) \| Ghi chú |

### 3.2 Tab «Biên nhận»
| Khối | Nội dung |
|---|---|
| 4 ô nhỏ | Phường/Xã · Quy trình · Số biên nhận · Địa chỉ tài sản |
| Bảng 1: *Người nộp hồ sơ* | Cột: Mục \| Người nộp (họ tên, số giấy tờ, địa chỉ…) |
| 3 ô nhỏ | Trạng thái · Bước đang làm · Luồng |
| Bảng 2: *Lỗi & cảnh báo của TB* | Cột: Mức \| Mã \| Nội dung (gồm cả lỗi lúc chạy) |

### 3.3 Tab «Chủ sử dụng»
| Khối | Nội dung |
|---|---|
| 4 ô nhỏ | Điều kiện cấp giấy · Đăng ký lần đầu · Nơi cấp (mặc định) · Số chủ |
| Bảng 1: *Chủ sử dụng* | Cột: # \| Họ tên \| Số giấy tờ \| Loại \| Năm sinh \| Giới \| Địa chỉ |
| 3 ô nhỏ | ⛔ Lỗi · ✎ Tự sửa · ⚠ Cảnh báo |
| Bảng 2: *Kiểm tra chủ sử dụng* | Mức \| Mã \| Nội dung (mã C01–C10) |

### 3.4 Tab «Thửa đất»
| Khối | Nội dung |
|---|---|
| 4 ô nhỏ | MĐSD chung · Thời hạn chung · Nguồn gốc chung · Số thửa |
| Bảng 1: *Thửa đất* | Cột: Tờ \| Thửa \| Diện tích \| MĐSD \| Thời hạn \| Nguồn gốc \| Địa chỉ (sau chuẩn hóa) |
| 3 ô nhỏ | Tổng diện tích · ⛔ Lỗi · ✎ / ⚠ |
| Bảng 2: *Kiểm tra thửa đất* | Mức \| Mã \| Nội dung (mã D01–D07) |

### 3.5 Tab «Giấy tờ» (dùng cho giai đoạn C)
| Khối | Nội dung |
|---|---|
| 4 ô nhỏ | Giai đoạn C (bật/tắt) · Số file · Đơn đăng ký · Thông báo xác nhận |
| Bảng 1: *File hồ sơ quét* | Cột: Loại \| Tên file \| Có trên máy |
| 3 ô nhỏ | ⛔ Lỗi · ⚠ Cảnh báo · Ghi chú |
| Bảng 2: *Kiểm tra file* | Mức \| Mã \| Nội dung (mã P01–P04) |

### 3.6 Tab «Cài đặt» (form)
| Trường | Kiểu | Mặc định |
|---|---|---|
| Địa chỉ VBDLIS | ô chữ | `https://bgi.mplis.gov.vn/` |
| Chrome (trống = tự tìm) | ô chữ + nút **Chọn…** | trống |
| chromedriver (trống = tự tải) | ô chữ + nút **Chọn…** | trống |
| Tài khoản chuyên viên (đúng chữ ở đầu trang VBDLIS) | ô chữ | trống. Dùng để so với tên đang đăng nhập, vd `abcct123` hay `bgi.xxx` (không bắt buộc có `bgi.`) |
| Phường/Xã | ô chữ | Phường Việt Yên (…) |
| Quy trình | ô chữ | `XA_KH2959` |
| Điều kiện cấp giấy | danh sách chọn (4 mục) | Chưa đủ điều kiện cấp giấy |
| Nơi cấp mặc định | ô chữ | Cục Cảnh sát QLHC về TTXH |
| Đăng ký lần đầu | ô tick | bật |
| Ẩn cửa sổ Chrome khi chạy | ô tick | tắt. Đưa cửa sổ ra ngoài màn hình, không tắt Chrome |
| Chế độ nhẹ | ô tick | tắt. Không tải ảnh/font, ẩn khối nặng, không chờ trang tải hết |
| Không tải (mẫu địa chỉ) | ô chữ | `*.png *.jpg … *.woff2 … *google-analytics.com*`. App tự bỏ mẫu chặn .js/.css/API |
| Ẩn khối (bộ chọn CSS) | ô chữ | trống. Ví dụ `#map, .footer`; chỉ ẩn, không xóa |
| Mô phỏng: % TB gặp lỗi giả | ô số 0–100 | 15 |
| Mô phỏng: hệ số thời gian | ô số 0.1–5 | 1.0 |

Nút ở cuối form:
- **Lưu cài đặt**
- **Mở thư mục dữ liệu**
- **Quên tiến độ của file đang nạp** (có hỏi xác nhận)

Dòng ghi chú ở chân form: đường dẫn thư mục dữ liệu và câu «Không lưu mật khẩu / mã OTP».

---

## 4. Cột phải: các nút điều khiển

Các khối xếp từ trên xuống dưới:

### 4.1 ▣ Phiên đăng nhập
- Mỗi luồng một dòng, dạng `● L1  <trạng thái>`. Chấm có màu theo trạng thái (xem §7.3). App tự làm mới các dòng này **mỗi 5 giây**.
- Nút **Đăng nhập / kiểm tra phiên…** mở cửa sổ đăng nhập (§5).

### 4.2 ▣ Dữ liệu
- **Nạp Excel…**: chọn file `.xlsx` / `.csv`.
- **Kiểm tra lại**: đọc lại file đang nạp và kiểm tra lại.
- **Tạo file mẫu**: tạo `mau_dung.xlsx` và `mau_co_loi.xlsx` (dữ liệu giả) rồi nạp luôn.

### 4.3 ▣ Chạy (bị khóa khi đang chạy)
| Điều khiển | Kiểu | Ghi chú |
|---|---|---|
| Số luồng (hồ sơ chạy cùng lúc) | ô số 1–4 | Đổi số này thì các dòng phiên ở §4.1 đổi theo |
| Chỉ chạy luồng | ô chữ, vd `2`, `2,3`, `2-4` | Chỉ mở các luồng này khi Chạy (vd chỉ L2 đã đăng nhập); trống = mọi luồng L1…Số luồng. Ghi luồng lớn hơn Số luồng → nút Chạy báo lỗi |
| Mô phỏng / Thật (VBDLIS) | 2 nút chọn | Thật hiện khóa nút Chạy |
| Chạy thử (dừng trước nút Lưu/Thực thi) | ô tick, mặc định **bật** | Dừng ngay trước bước không hoàn tác được |
| Công đoạn | chữ xám (không còn ô tick giai đoạn) | Tự xác định theo trạng thái từng TB: ○ chưa làm → Tiếp nhận + Nhập đơn → dừng ◐ chờ LĐ ký; ◐ → 5 tác vụ (khi đã gán thư mục TB). Dòng xám cho biết lượt tới làm gì |
| Hồ sơ đang chọn | ‹ TB › · ô Trạng thái · gợi ý · «→ TB chưa xong» · «Chi tiết…» | Ô Trạng thái như tiện ích: ○ Chưa làm / ○ Đã tiếp nhận / ◐ Đã chuyển LĐ / ✓ Xong / ⏸ Tạm hoãn / ↺ Làm lại từ Tiếp nhận. Chỉ đổi tiến độ app ghi (hỏi xác nhận, hạ mức thì cảnh báo TRÙNG) |

### 4.4 ▣ Điều khiển
- **▶ Chạy**: nút nổi bật. Chỉ bấm được khi đã nạp file, không có lỗi cấp file, còn ít nhất 1 TB đủ dữ liệu và đang ở chế độ Mô phỏng. TB lỗi dữ liệu (⛔) luôn bị bỏ qua, không nhập.
- **⏸ Tạm dừng**: bấm xong thì đổi thành **▶ Chạy tiếp**.
- **■ Dừng**: làm nốt bước an toàn đang dở rồi dừng.
- **Thanh tiến độ**: số TB đã xong trên tổng số TB.
- **Dòng trạng thái**, ví dụ:
  - «Chưa nạp dữ liệu»
  - «Sẵn sàng – bấm Chạy»
  - lý do nút Chạy bị khóa
  - «Đang chạy 3/10…»
  - tổng kết sau khi chạy xong

### 4.5 ▣ Kết quả (đáy cột)
- **Xuất file kết quả (.xlsx)**: khóa khi đang chạy hoặc chưa có dữ liệu.

### 4.6 Nút nào bấm được lúc nào
| Tình huống | Chạy | Tạm dừng | Dừng | Xuất file | Khối «Chạy» |
|---|---|---|---|---|---|
| Chưa nạp file | ✗ | ✗ | ✗ | ✗ | ✓ |
| Đã nạp, có TB ⛔ (còn TB đủ dữ liệu) | ✓ (bỏ qua TB ⛔) | ✗ | ✗ | ✓ | ✓ |
| Đã nạp, lỗi cấp file hoặc mọi TB ⛔ | ✗ (hiện lý do) | ✗ | ✗ | ✓ | ✓ |
| Đã nạp, hợp lệ, Mô phỏng | ✓ | ✗ | ✗ | ✓ | ✓ |
| Đã nạp, hợp lệ, Thật | ✗ (chưa port) | ✗ | ✗ | ✓ | ✓ |
| Đang chạy | ✗ | ✓ | ✓ | ✗ | ✗ (khóa) |

---

## 5. Cửa sổ «Đăng nhập VBDLIS cho từng luồng»

Đây là cửa sổ con, nằm trên cửa sổ chính.

**Hướng dẫn ở đầu cửa sổ:**
1. Bấm «Mở Chrome» ở từng luồng.
2. Đăng nhập VBDLIS và gõ mã Google Authenticator trong Chrome vừa mở.
3. Bấm «Kiểm tra».

Cảnh báo: **⚠ Mỗi luồng chỉ để ĐÚNG 1 tab VBDLIS.** Hai tab chung một hồ sơ sẽ bị văng.

**Bảng luồng:**

| Luồng | Cổng | Trạng thái | Nút |
|---|---|---|---|
| L1 | 9222 | (chữ trạng thái, §7.3) | **Mở Chrome** · **Kiểm tra** · **Ẩn** · **Hiện** |
| L2 | 9223 | … | … |

**Chân cửa sổ:** **Mở tất cả** · **Kiểm tra tất cả** · **Đóng** (bên phải).

**Hành vi:**
- **Mở Chrome** mở Chrome *thường*, không có cờ tự động hóa, dùng hồ sơ riêng `%LOCALAPPDATA%\VbdlisAuto\profiles\wN` và cổng `9221+N`.
  - Nếu Chrome của luồng đó đã mở sẵn thì app dùng lại, không mở thêm.
  - Nếu hồ sơ đang bị một Chrome khác giữ (mở không có cổng) thì app báo người dùng đóng cửa sổ đó.
- **Kiểm tra** gắn Selenium vào Chrome, đọc tên tài khoản ở đầu trang (vd `abcct123`, `bgi.xxx`) và so với *Tài khoản chuyên viên* ở tab Cài đặt (nếu có điền).
  - Lần đầu bấm, app hỏi có cho tự tải chromedriver không (khoảng 10 MB).
- **Ẩn / Hiện** đưa cửa sổ Chrome ra ngoài màn hình hoặc kéo về lại. Phiên vẫn giữ.
- Mọi thao tác trong cửa sổ này chạy nền, nên không làm treo giao diện. Kết quả về trên dòng trạng thái của luồng.

---

## 6. Bảng dữ liệu Excel (giữa màn hình)

**Cột:**

| TB | Hàng | Số biên nhận | Chủ sử dụng | Thửa | Trạng thái | Bước | Luồng | Lỗi | Cảnh báo | Thời điểm |
|---|---|---|---|---|---|---|---|---|---|---|

- Ba cột *Chủ sử dụng*, *Bước* và *Cảnh báo* tự giãn theo bề rộng cửa sổ.
- Có thanh cuộn dọc và ngang.
- Chọn một dòng thì các tab ở vùng trên hiện TB đó.
- Mỗi dòng cập nhật realtime khi luồng chạy tới TB của nó.
- Nền dòng có màu theo trạng thái, xem §7.1.

---

## 7. Trạng thái và màu

### 7.1 Trạng thái TB (cột «Trạng thái» và nền dòng)
| Trạng thái | Ý nghĩa | Màu nền |
|---|---|---|
| `Chưa chạy` | Chưa chạy | trắng; hồng `#fde0e3` nếu TB có lỗi cứng |
| `Chờ` | Đã vào hàng đợi | xám nhạt `#f4f4f4` |
| `đang chạy` | Một luồng đang làm | xanh nhạt `#d9ecff` |
| `○ Đã tiếp nhận` | Xong giai đoạn A | vàng nhạt `#fff4cc` |
| `◐ Đã chuyển LĐ` | Xong giai đoạn B | vàng nhạt `#fff4cc` |
| `✓ Xong` | Xong giai đoạn C | xanh lá nhạt `#e2f4e4` |
| `◇ Chạy thử xong` | Chạy thử dừng trước nút ⚠ | xanh lam nhạt `#e3eefa` |
| `✗ Lỗi` / `✗ Dữ liệu` | Lỗi lúc chạy / lỗi dữ liệu | hồng `#fde0e3` |
| `⚠ Cần kiểm tra tay` | Lỗi xảy ra **sau khi đã bấm** nút không hoàn tác được. Lần sau app không tự chạy lại TB này | cam nhạt `#fbe0cf` |

### 7.2 Mức thông báo
| Ký hiệu | Mức | Tác động | Màu chữ |
|---|---|---|---|
| ⛔ | Lỗi cứng | Bỏ qua TB đó (lỗi cấp file thì khóa nút Chạy) | `#b00020` |
| ✎ (🔧 trong file kết quả) | Tự sửa | App đã chuẩn hóa, chỉ để biết | `#1f5fa8` |
| ⚠ | Cảnh báo | Vẫn chạy | `#9a5b00` |

### 7.3 Trạng thái phiên đăng nhập (chấm ● ở cột phải và dòng trạng thái trong cửa sổ đăng nhập)
| Mã | Chữ hiển thị (ví dụ) | Màu |
|---|---|---|
| off | Chrome chưa mở | xám `#666` |
| other | Chưa ở trang VBDLIS | xám |
| login | Đang ở trang đăng nhập | đỏ `#b00020` |
| tabs | Có 2 tab VBDLIS trong cùng hồ sơ – đóng bớt | đỏ |
| vbdlis | Đang ở VBDLIS – bấm Kiểm tra để xác nhận | nâu cam `#9a5b00` |
| ok | Đã đăng nhập: abcct123 | xanh lá `#107c10` |
| err | Lỗi gắn Selenium / sai tài khoản | đỏ |

### 7.4 Trạng thái luồng (bảng «Các luồng» ở tab Tổng quan)
Bảng có các cột: Luồng, Trạng thái, Đang làm (số TB), Ghi chú.

| Trạng thái | Ý nghĩa |
|---|---|
| `—` | Luồng chưa chạy |
| `chạy` | Đang mở phiên hoặc đang làm TB ở cột «Đang làm» |
| `lỗi` | Luồng gặp lỗi (mất phiên, Chrome sập, 5 TB lỗi liên tiếp…). Chấm phiên ở cột phải chuyển đỏ |
| `dừng` | Luồng đã kết thúc: hết TB, bấm Dừng hoặc bị dừng vì lỗi. Lý do ghi ở cột Ghi chú |

---

## 8. Vùng thông báo (dưới cùng)

### 8.1 Tab «Thông báo lỗi»
- Ô **Lọc**: Tất cả · ⛔ Lỗi · ✎ Tự sửa · ⚠ Cảnh báo. Bên cạnh có bộ đếm.
- Bảng có các cột: Mức \| Mã \| TB \| Hàng \| Vị trí \| Nội dung.
- **Bấm đúp** một dòng thì app nhảy tới TB đó, chọn dòng TB ở bảng giữa và mở tab liên quan.
- Bảng gồm cả lỗi kiểm tra dữ liệu lẫn lỗi lúc chạy.

### 8.2 Tab «Nhật ký chạy»
- Ô chữ font Consolas. Mỗi dòng có dạng `HH:MM:SS <ký hiệu> nội dung`.
- Màu theo ký hiệu: ⛔ đỏ · ⚠ nâu cam · ✓ xanh lá · ◇ xanh lam · ↻ (thử lại) xám.
- Nhật ký cũng được ghi ra file `%LOCALAPPDATA%\VbdlisAuto\logs\app_YYYYMMDD.log`.

---

## 9. Luồng chạy (để vẽ sơ đồ trạng thái)

### 9.1 Các giai đoạn và bước (⚠ là nút không hoàn tác được)
- **A – Tiếp nhận**, kết thúc ở trạng thái ○:
  1. Mở Tiếp nhận hồ sơ
  2. Điền Phường/Xã, Quy trình
  3. Điền Số biên nhận
  4. Điền người nộp
  5. Thêm thửa (lặp cho từng thửa)
  6. ⚠ Lưu hồ sơ
  7. ⚠ Thực thi → Nhập đơn
- **B – Nhập đơn**, kết thúc ở trạng thái ◐:
  1. Mở Nhập đơn đăng ký
  2. Kiểm Mã đơn
  3. Chủ 1…n
  4. Thửa (lặp cho từng thửa)
  5. Đối chiếu
  6. ⚠ Lưu đơn
  7. ⚠ Thực thi → Lãnh đạo
- **C – Hồ sơ quét**, kết thúc ở trạng thái ✓:
  1. Tìm hồ sơ thụ lý
  2. Lưu kho hồ sơ quét
  3. ⚠ Kết ISO
  4. ⚠ Trả hồ sơ

### 9.2 Quy tắc
- Các luồng lấy TB từ **một hàng đợi chung**. Mỗi luồng làm một TB tại một thời điểm.
- Chạy lại thì app bỏ qua TB đã xong và **làm tiếp từ giai đoạn chưa xong**. Ví dụ: TB đã ○ thì chỉ chạy B.
- Không còn ô chọn giai đoạn: lượt chạy xét đủ A → B → C theo trạng thái từng TB. Chạy thật, TB vừa chuyển Lãnh đạo thì dừng ở ◐ (chờ ký); lượt sau làm 5 tác vụ. ⏸ Tạm hoãn thì không chạy.
- Ở mỗi nút ⚠, app ghi mốc «đã bấm» trước khi bấm và mốc «đã xác nhận» sau khi thấy trang xác nhận. Nếu có lỗi nằm giữa hai mốc, TB chuyển sang **⚠ Cần kiểm tra tay**.

### 9.3 Xử lý lỗi lúc chạy (cột «Hành động» trong danh mục mã)
| Hành động | Ví dụ mã | Kết quả |
|---|---|---|
| Cảnh báo, chạy tiếp | W-SBN-DUNG, W-GTTT-TONTAI | Ghi cảnh báo |
| Bỏ thửa, chạy tiếp | W-THUA-TONTAI | Bỏ thửa đó |
| Thử lại (tối đa 2 lần) | K-TIMEOUT, K-KHONGTHAY, K-TRANG-LAI | Ghi `↻` trong nhật ký |
| Tạm hoãn TB | W-MADON, W-DOICHIEU, W-TOAST-LOI | TB thành `✗ Lỗi`, luồng chuyển sang TB khác |
| Dừng luồng | S-DANGXUAT (mất phiên), K-CRASH (Chrome sập) | **Trả TB về hàng đợi** cho luồng khác |
| Dừng luồng (circuit breaker) | W-5TB-LIEN | 5 TB lỗi liên tiếp thì dừng luồng |
| Khóa TB | M-LUUHOSO, M-THUCTHI, M-KETISO, M-TRAHOSO | `⚠ Cần kiểm tra tay` |

Danh mục đầy đủ có khoảng 35 mã, xem `vbdlis_auto/catalog.py` hoặc README §8.2. Khi có lỗi, app chụp màn hình vào `anh-loi\`.

---

## 10. Kiểm tra dữ liệu: các mã cần hiện trên giao diện

| Nhóm | Mã | Nội dung chính |
|---|---|---|
| File (F) | F01 file .xls đời cũ · F02 không mở/đọc được, thiếu hàng tiêu đề · F03 thiếu cột bắt buộc · F04 file đang mở trong Excel · F05 (⚠) có cột ngày app không nhập | |
| TB (T) | T01 thiếu số TB · T02 trùng số TB · T03 thiếu Số biên nhận (✎ tự ghép nếu được) · T04 sai định dạng SBN · T05 SBN không khớp danh sách thửa · T06 trùng SBN · T07 thiếu địa chỉ · T08 thiếu chủ / thiếu thửa · T09 thiếu thông tin người nộp | |
| Chủ (C) | C01 thiếu họ tên · C02 số giấy tờ sai độ dài · C03 số bị lưu kiểu số hoặc số mũ · C04 (✎) CCCD 11 số → thêm 0 · C05 CMND 9 số thiếu năm sinh/giới · C06 năm sinh sai · C07 giới tính sai · C08 năm sinh/giới không khớp CCCD · C09 trùng số giấy tờ · C10 thiếu địa chỉ | |
| Thửa (D) | D01 thiếu tờ/thửa · D02 diện tích không phải số (✎ nếu chuẩn hóa được) · D03 không rõ dấu nghìn/thập phân · D04 thiếu MĐSD · D05 (✎) ONT, ONT+CLN… → ODT, Lâu dài · D06 thửa ghi 2 lần · D07 thửa trùng với TB khác | |
| File quét (P, chỉ khi bật C) | P01 thiếu file ĐĐK/TBXN · P02 không thấy file PDF · P03 đường dẫn quá dài · P04 (⚠) tên file không khớp thửa | |

**Cột bắt buộc trong Excel:** Số TB · Số biên nhận · Địa chỉ tài sản · Chủ sử dụng · Thửa đất.

**Cột tùy chọn:** MĐSD · Người nộp · File hồ sơ · Ghi chú.

---

## 11. File kết quả xuất ra

- App làm **bản sao** file gốc. File gốc không bị sửa.
- Bản sao có thêm 7 cột: Trạng thái \| Bước \| Lỗi \| Cảnh báo \| Thời điểm \| Luồng \| Ảnh lỗi.
- Dòng được tô màu theo trạng thái như §7.1, kể cả các dòng nối tiếp của TB nhiều dòng.
- Có thêm sheet **Tổng hợp**: Trạng thái \| Số TB.

---

## 12. Dữ liệu lưu trên máy

Tất cả nằm ở `%LOCALAPPDATA%\VbdlisAuto\`:

| Thư mục / file | Nội dung |
|---|---|
| `profiles\wN` | Hồ sơ Chrome của từng luồng, nơi giữ phiên đăng nhập |
| `state\` | Tiến độ theo từng file Excel: chỉ số TB, trạng thái, bước và mã lỗi, **không có** tên hay số giấy tờ |
| `logs\` | Nhật ký theo ngày |
| `anh-loi\` | Ảnh chụp màn hình khi có lỗi |
| `settings.json` | Cài đặt ở tab Cài đặt |

---

## 13. Gợi ý khi dựng thiết kế mới

- Giữ **một nguồn sự thật** về trạng thái TB, dùng chung cho bảng Excel, các tab, bảng luồng và file xuất. Ký hiệu ○ ◐ ✓ ◇ ✗ ⚠ dùng thống nhất ở mọi nơi.
- Nút **Chạy** phải luôn có **dòng lý do** khi bị khóa. Người dùng cần biết tại sao không chạy được.
- Cảnh báo «1 luồng = 1 tab VBDLIS» nên luôn hiện ở cửa sổ đăng nhập. Trạng thái `tabs` cần nổi bật (đỏ).
- Khi đang chạy thì khóa toàn bộ khối «Chạy». Chỉ để Tạm dừng và Dừng.
- Thao tác Chrome và mạng không được làm treo giao diện. Trong lúc chờ, hiện trạng thái «Đang mở…» hoặc «Đang kiểm tra…».
- Chế độ Thật sau này cần một bước **xác nhận trước khi bấm Chạy**, vì không có Chạy thử thì bước ⚠ là thật.
