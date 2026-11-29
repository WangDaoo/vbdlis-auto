# VBDLIS Auto: tóm tắt dự án

Cập nhật ngày 29/11/2026, phiên bản **v0.2.0**.

Mọi tên, số giấy tờ và số TB trong tài liệu này là dữ liệu giả.

---

## 1. Dự án là gì

VBDLIS Auto là ứng dụng Windows chạy ngoài trình duyệt, dùng để nhập hồ sơ đất đai lên VBDLIS từ file Excel. Đây là bản dựng lại tiện ích Chrome `08_VBDLIS_DIEN_NHANH`. Mục tiêu:

- **Đọc Excel:** mỗi TB là một dòng.
- **Kiểm tra dữ liệu trước khi chạy:** TB sai hoặc thiếu dữ liệu thì bỏ qua, chỉ nhập TB đủ dữ liệu.
- **Chạy nhiều luồng cùng lúc:** mỗi luồng là một Chrome và một hồ sơ riêng.
- **Gặp lỗi thì bỏ TB đó, làm TB khác.** Lỗi được ghi vào một cột riêng trong file kết quả.

Thành phần chính:

| Phần | Ở đâu |
|---|---|
| Bản thiết kế đầy đủ (kiến trúc, mã lỗi, chính sách lỗi) | [README.md](README.md) |
| Sơ đồ mọi trường hợp thiếu / sai dữ liệu | [SO_DO_TRUONG_HOP.md](SO_DO_TRUONG_HOP.md) |
| Ứng dụng Python + tkinter (mã nguồn, cách chạy) | [app_python/README.md](app_python/README.md) |
| Mô tả chức năng giao diện | [app_python/CHUC_NANG.md](app_python/CHUC_NANG.md) |
| File exe để tải | [GitHub Releases](https://github.com/WangDaoo/vbdlis-auto/releases) |

---

## 2. Tình trạng hiện tại

### Đã chạy được

| Mảng | Nội dung |
|---|---|
| Nạp và kiểm tra Excel | Đọc `.xlsx` / `.csv`, tách ô chủ / thửa, chạy các mã kiểm tra F / T / C / D / P. TB có lỗi cứng bị khóa, không chạy. |
| Thư mục hồ sơ quét | Tìm thư mục `TB <số>` (sâu tối đa 3 tầng), ghép file `…DDK.pdf` và `…TBXN.pdf` cho giai đoạn C. |
| Hàng đợi nhiều luồng | 1–32 luồng lấy TB từ một hàng đợi chung. TB chưa làm bước nào chạy trước, TB dở dang chạy sau. Có thử lại, dừng luồng sau 5 lỗi liên tiếp, khóa ⚠ sau nút không hoàn tác được, tạm dừng / dừng. |
| Chế độ Mô phỏng | Chạy đủ toàn bộ luồng việc với lỗi giả để thử giao diện và hàng đợi. |
| Đăng nhập | Mở Chrome thường cho từng luồng. Tự điền tài khoản / mật khẩu cho mọi luồng, gửi chung một mã Google Authenticator, tích «lưu 24h». Kiểm tra phiên qua tên `bgi.*` ở đầu trang. |
| Theo dõi luồng | Tab «Luồng»: luồng nào đang làm TB nào, bước nào, cửa sổ đang ẩn hay hiện. Ẩn / hiện từng luồng hoặc tất cả. |
| Xếp cửa sổ Chrome | Lưới kín màn hình, lưới 3/5 bên phải, nửa trái, xếp chồng. |
| Tiến độ trên Chrome | Khung nhỏ góc dưới phải mỗi trang (TB, bước, số xong / lỗi) và tiền tố `[L3 ► 9101]` trên tiêu đề tab. Bật / tắt được. |
| Chế độ nhẹ | Không tải ảnh / font, chặn theo mẫu địa chỉ, ẩn khối nặng. |
| Tiến độ bền vững | Lưu theo từng file Excel; lần sau bỏ qua TB đã xong. |
| Xuất kết quả | Bản sao file gốc kèm 7 cột trạng thái / lỗi và sheet *Tổng hợp*. |
| Đóng gói | Một file `VbdlisAuto.exe` (PyInstaller), không cần cài Python. |

### Chưa làm

- **Các bước nhập liệu trên trang VBDLIS thật chưa được port sang Python.** Bước nào chưa có thì báo `K-CHUAPORT`, nên chế độ **Thật** mới làm được đăng nhập và kiểm tra phiên.
  - Thứ tự port: giai đoạn A (Tiếp nhận), rồi B (Nhập đơn → chuyển Lãnh đạo), rồi C (Hồ sơ quét → Kết ISO → Trả hồ sơ).
  - Trong lúc chờ, nhập thật vẫn dùng tiện ích Chrome `08_VBDLIS_DIEN_NHANH`.
- **Tự đăng nhập mới thử trên trang giả lập.** Cần thử với 1–2 luồng trên VBDLIS thật trước khi chạy nhiều luồng.

---

## 3. Các việc đã làm (theo thứ tự)

1. **Thiết kế:** bản thiết kế ứng dụng Windows (README) và sơ đồ trường hợp nhập liệu (SO_DO_TRUONG_HOP.md).
2. **Ứng dụng Python + tkinter:** nạp Excel, kiểm tra dữ liệu, hàng đợi nhiều luồng, chế độ Mô phỏng, tiến độ bền vững, xuất kết quả.
3. **Giao diện theo bản mẫu:** các tab Tổng quan / Biên nhận / Chủ sử dụng / Thửa đất / Giấy tờ / Cài đặt, cột nút điều khiển bên phải, vùng Thông báo lỗi và Nhật ký. Giao diện sáng.
4. **Chế độ nhẹ cho trang VBDLIS.**
5. **Đưa lên GitHub, phát hành v0.1.0** (28/11/2026).
6. **Thứ tự hàng đợi theo tiện ích 1.21.46:** TB chưa làm chạy trước, TB dở dang chạy sau.
7. **Nhiều luồng:** tối đa 32 luồng (cổng 9222–9253), thêm tab «Luồng», ẩn / hiện cửa sổ theo luồng.
8. **Tự đăng nhập hàng loạt** với mã Google Authenticator dùng chung, xếp cửa sổ Chrome, tiến độ và lỗi ngay trên trang Chrome, tắt hỏi «Lưu mật khẩu?».
9. **Phát hành v0.2.0** (29/11/2026).

---

## 4. Kiến trúc ngắn gọn

```
Excel (.xlsx) ─► excel_io + parsing ─► validator ─► danh sách TB (lỗi cứng thì khóa)
                                                         │
ui.py (tkinter) ◄── hàng đợi sự kiện ◄── engine.py ◄──────┘  hàng đợi chung, N luồng
     │                                        │
     │                                        ├─ DemoRunner: mô phỏng
     │                                        └─ RealRunner: gắn vào Chrome đã đăng nhập (bước nhập chưa port)
     │
     ├─ chrome.py: mở Chrome luồng N (hồ sơ riêng, cổng 9221+N), kiểm phiên, chế độ nhẹ
     └─ cdp.py:    điều khiển Chrome qua cổng gỡ lỗi – tự đăng nhập, ẩn / hiện, xếp cửa sổ, khung tiến độ
```

| File | Vai trò |
|---|---|
| `vbdlis_auto/ui.py` | Giao diện; chỉ luồng chính đụng widget |
| `vbdlis_auto/engine.py` | Hàng đợi, luồng, thử lại, khóa ⚠, thứ tự TB |
| `vbdlis_auto/chrome.py` | Mở Chrome theo luồng, gắn Selenium, chế độ nhẹ |
| `vbdlis_auto/cdp.py` | Lệnh DevTools trực tiếp (không cần chromedriver) |
| `vbdlis_auto/excel_io.py`, `parsing.py`, `validator.py` | Đọc / xuất Excel, tách ô, mã kiểm tra |
| `vbdlis_auto/catalog.py` | Bảng mã lỗi lúc chạy |
| `vbdlis_auto/state.py`, `config.py` | Tiến độ bền vững, cài đặt |
| `vbdlis_auto/scan_dir.py` | Tìm thư mục hồ sơ quét |
| `vbdlis_auto/tao_file_mau.py` | Tạo file Excel mẫu (dữ liệu giả) |

Dữ liệu của app nằm ở `%LOCALAPPDATA%\VbdlisAuto\` (profiles, logs, state, settings.json).

---

## 5. Quy tắc an toàn đã đặt

- **Một luồng = một hồ sơ Chrome = đúng một tab VBDLIS.** Hai tab chung một hồ sơ sẽ bị văng.
- **Mật khẩu và mã Google Authenticator chỉ nằm trong bộ nhớ.** Không ghi vào settings, nhật ký hay hồ sơ Chrome.
- **Captcha phải làm tay.** Gặp captcha, luồng dừng và hiện cửa sổ; app không giải captcha.
- **Chạy thử** (mặc định bật): dừng trước nút ⚠ không hoàn tác được đầu tiên.
- **Sau khi đã bấm nút ⚠ mà gặp lỗi:** TB chuyển sang «Cần kiểm tra tay», không tự chạy lại.
- **Tiến độ chỉ lưu số TB, trạng thái, bước và mã lỗi.** Không lưu tên hay số giấy tờ.

---

## 6. Kiểm thử

- **130 test tự động** (`python -m unittest discover -s tests` trong `app_python`), không cần Chrome, gồm:
  - kiểm tra dữ liệu;
  - hàng đợi và thứ tự TB;
  - nhiều luồng;
  - chế độ nhẹ;
  - xếp lưới cửa sổ;
  - logic mã dùng chung.
- **Thử giao diện và tự đăng nhập** trên trang VBDLIS **giả lập** (máy cục bộ, tài khoản giả):
  - Mã sai: các luồng chờ mã mới.
  - Mã đúng: cả 3 luồng vào được sau khoảng 12 giây.
  - Không file nào chứa mật khẩu.

---

## 7. Việc tiếp theo

1. Thử tự đăng nhập với 1–2 luồng trên VBDLIS thật; chỉnh cách nhận ô nếu trang khác trang giả lập.
2. Port giai đoạn A sang `RealRunner.do` (lấy từ `page-setter.js` và `08_VBDLIS_DIEN_NHANH`); thử trên một hồ sơ với Chạy thử bật, rồi mới mở khóa chế độ Thật.
3. Port giai đoạn B, rồi C.
