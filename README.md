# VBDLIS Tự Động – nhập hồ sơ đất đai từ Excel vào VBDLIS

Repo có **2 bản app độc lập**, mỗi bản một thư mục. Chọn bản theo địa bàn đang làm:

| | [viet-yen/](viet-yen/) | [bac-lung/](bac-lung/) |
|---|---|---|
| Địa bàn | Phường Việt Yên | Xã Bắc Lũng |
| Nghiệp vụ | Tiếp nhận → Nhập đơn → Hoàn tất & Trả hồ sơ | **Giống Việt Yên** |
| Bước Lưu kho hồ sơ quét | Đơn đăng ký + **1** Thông báo | Đơn đăng ký + **nhiều** Thông báo (mỗi thửa 1 file `TBT <tờ>_<thửa>.pdf`) |
| Mã nguồn | Bản cũ (commit `5c1cca9`) + phần giải CAPTCHA | Bản mới, giao diện gọn |
| Chế độ Thật | Mới làm được Đăng nhập / Kiểm phiên (các bước nhập chưa port – như bản cũ) | Chạy được cả 3 giai đoạn |
| Chạy bằng Python | `cd viet-yen\app_python` rồi `python -m vbdlis_auto` | `cd bac-lung\app_python` rồi `python -m vbdlis_auto` |
| Bản 1 file (all-in-one) | `viet-yen/app_python/vbdlis_auto_all_in_one.py` | `bac-lung/app_python/vbdlis_auto_all_in_one.py` |
| File exe (`build_exe.ps1`) | `VbdlisAuto-VietYen.exe` | `VbdlisAuto-BacLung.exe` |
| Dữ liệu trên máy | `%LOCALAPPDATA%\VbdlisAutoVietYen\` | `%LOCALAPPDATA%\VbdlisAuto\` |
| Cổng Chrome của luồng N | 9321 + N | 9221 + N |

Hai bản dùng **thư mục dữ liệu và cổng Chrome riêng**, nên mở song song được, phiên đăng nhập không lẫn nhau.

## Thư mục

```
viet-yen/      app Việt Yên: README (thiết kế gốc), SO_DO_TRUONG_HOP, TOM_TAT_DU_AN, app_python/, mau-excel/
bac-lung/      app Bắc Lũng: README, app_python/, mau-excel/ (Excel + thư mục scan mẫu)
skills/        skill Claude Code dùng chung (lập Excel, nhập đơn, quy trình hồ sơ)
```

Mỗi `app_python/` có README riêng (cài đặt, chạy, build exe) và `CHUC_NANG.md` (danh sách chức năng).
Test: `python -X utf8 -m unittest -q` trong thư mục `app_python/` của bản đó.

## Dữ liệu

Mọi họ tên, số giấy tờ, số TB, số biên nhận, tờ/thửa trong repo là **dữ liệu giả**.
`.gitignore` chặn mọi `*.xlsx`, `*.pdf`, `settings.json`; chỉ file mẫu trong `*/mau-excel/` được ngoại lệ.
Tài khoản, mật khẩu, mã Google Authenticator chỉ nhập trong app và không ghi vào file nào của repo.
