# VBDLIS Tự Động – nhập hồ sơ đất đai từ Excel vào VBDLIS

## Giao diện chung cho ba địa bàn

Tải [ứng dụng Windows và trang giả lập Bắc Lũng](https://github.com/WangDaoo/vbdlis-auto/releases/tag/v0.3.0-rc.1). Chọn `VBDLIS.exe` để dùng ứng dụng hoặc `Bac-Lung-demo.zip` để mở [trang giả lập ngoại tuyến](demo/README.md).

**Dùng bản EXE trên Windows 10/11 x64** — Chép riêng `dist\VBDLIS.exe` vào thư mục bạn có quyền ghi rồi nhấp đúp. Máy nhận không cần cài Python hoặc Excel. Lần đầu trên mỗi máy, vào **Nâng cao → Cài đặt** để cấu hình tài khoản từng địa bàn. Hồ sơ, mật khẩu, phiên Chrome và nhật ký của máy cũ không đi kèm tệp EXE.

Ứng dụng ưu tiên Chrome có sẵn. Nếu chưa có Chrome, giao diện mở bằng trình duyệt mặc định và khi bạn mở luồng, Selenium Manager sẽ thử tải Chrome for Testing. Lần đầu dùng hoặc khi đổi phiên bản Chrome có thể cần mạng để tải ChromeDriver tương thích. Nếu mạng cơ quan chặn tải, có thể cài Chrome và chọn đường dẫn ChromeDriver tương ứng trong Cài đặt.

Mở [VBDLIS.pyw](VBDLIS.pyw) trên Windows bằng Python 3.12. Chọn **Bắc Lũng**, **Việt Yên** hoặc **Nghĩa Phương** trên thanh đầu cửa sổ. Mỗi tab giữ tệp, bộ lọc, tiến độ, nhật ký và cấu hình nghiệp vụ riêng. Giao diện chạy trên máy qua địa chỉ `127.0.0.1`. Bản Nghĩa Phương dùng các mô-đun của ứng dụng Python gốc trong [nghia-phuong/](nghia-phuong/app_python/vbdlis_auto/).

**Dùng hằng ngày** — Chọn địa bàn, nạp **Tệp Excel**, chọn hoặc dán đường dẫn **Thư mục PDF**, nhập hoặc chọn tài khoản **Chuyển lãnh đạo** rồi bấm **Chạy**. Bản này luôn chạy thật. Đối chiếu người nhận và số TB trên cửa sổ xác nhận trước khi bấm **Chạy thật**. Ứng dụng chuẩn bị các cửa sổ Chrome cần thiết theo nhóm tối đa 4 luồng và kiểm tra tài khoản trước khi nhập.

Khung dưới hiện một ô cho mỗi TB theo thứ tự tệp. Bấm vào TB để xem chi tiết hoặc chọn một trạng thái để lọc. **Đã chuyển lãnh đạo** và **Hoàn tất** là hai mốc khác nhau. Khi ứng dụng yêu cầu xác thực, bấm **Mở xác thực** để xử lý trên Chrome.

Khi gặp CAPTCHA, bấm **Mở thư mục** để xem thư mục [Captcha](Captcha/) cạnh `VBDLIS.exe` hoặc `VBDLIS.pyw` trong File Explorer. Nút này dùng chung cho ba địa bàn. Ứng dụng không chạy tệp trong thư mục và vẫn chờ bạn xác thực trên Chrome. Git bỏ qua các tệp bạn đặt trong thư mục này.

### Thiết lập ban đầu trong Nâng cao

1. Trong **Cài đặt** của từng địa bàn, kiểm tra tài khoản đăng nhập, chuyên viên nhận, địa bàn và giai đoạn. Ứng dụng nhớ các tài khoản lãnh đạo đã chọn riêng cho từng địa bàn.
2. Trong **Luồng Chrome**, chọn thư mục chung chứa các thư mục `w1`, `w2`, …, `w32`. Lần đầu, ứng dụng lấy đường dẫn từ Bắc Lũng. Nếu đường dẫn trỏ vào một phiên `wN` có thư mục `Default`, ứng dụng dùng thư mục cha. Thiết lập chung lưu tại `%LOCALAPPDATA%\VbdlisDesk\chrome.json` sau khi đổi thư mục. Ứng dụng giữ nguyên các thư mục cũ.
3. Để tự đổi tài khoản, vào **Cài đặt** từng địa bàn, nhập **Tài khoản đăng nhập** và mật khẩu ở **Tự đổi tài khoản khi chuyển địa bàn**. Bấm **Lưu cài đặt** để kiểm tra ngay. Mật khẩu mặc định chỉ dùng trong lần mở ứng dụng này. Nếu chọn **Ghi nhớ trên máy này**, ứng dụng lưu bản mã hóa bằng Windows DPAPI theo địa bàn, tài khoản và địa chỉ web. Có thể chọn **Quên mật khẩu**. Nếu dùng SSO ở tên miền khác, hãy điền đúng địa chỉ trang đăng nhập tin cậy trong mục **Trang đăng nhập riêng (SSO)**.
4. Khi bạn chuyển tab, ứng dụng giữ phiên đúng, đăng xuất phiên sai qua nút trên trang, đăng nhập tài khoản của địa bàn mới và kiểm tra lại. Ứng dụng thử một phiên trước rồi xử lý tối đa bốn phiên cùng lúc. Nếu gặp OTP hoặc CAPTCHA, hãy hoàn tất xác thực trên Chrome. Nếu thiếu mật khẩu, ứng dụng giữ phiên cũ. Nếu đăng nhập bị từ chối, ứng dụng dừng và không tự gửi lại mật khẩu khi cập nhật trạng thái. Khi một địa bàn đang chạy, việc đổi phiên được hoãn đến khi lượt đó kết thúc. Lần mở ứng dụng ban đầu chỉ kiểm phiên.
5. Chọn **Lưới Chrome** để xem trạng thái, bấm đúp vào một ô để hiện cửa sổ tương ứng. Chụp ảnh tự động chỉ chạy khi bật tùy chọn và đang xem lưới.

Trong bản chung, các luồng dùng cổng 9222–9253. Tránh chạy bản riêng đồng thời trên cùng phiên Chrome. Việt Yên hiện chỉ hỗ trợ đăng nhập và kiểm phiên trên web thật, chưa hỗ trợ nhập hồ sơ thật.

### Đóng gói lại trên Windows

Chạy trong thư mục gốc bằng PowerShell với Python 3.12 x64. Chỉ cần chép tệp `dist\VBDLIS.exe` vừa tạo sang máy nhận.

```powershell
python -m venv build\pack-env
& .\build\pack-env\Scripts\python.exe -m pip install -r desktop\requirements-build.txt
& .\build\pack-env\Scripts\python.exe -m PyInstaller --noconfirm --workpath build\onefile --distpath dist desktop\portable.spec
```

### Dành cho người kiểm thử

Trang giả lập Bắc Lũng nằm trong [demo/](demo/README.md). Mở `demo/bac-lung/index.html` hoặc chạy `python demo/serve.py` rồi truy cập [localhost](http://127.0.0.1:8765/). Kiểm tra cả hai cách mở bằng `python -m unittest demo.test_demo` khi máy đã có Chrome và Playwright.

Dùng `python VBDLIS.pyw --test` để mở chế độ mô phỏng với cấu hình riêng trong `%LOCALAPPDATA%\VbdlisDesk\kiem-thu` và các cổng 9422–9453. Chỉ chế độ này mới hiện công cụ tạo mẫu, chọn nguồn chạy và chạy thử. Nếu chọn nguồn VBDLIS trong lúc kiểm thử, **Chạy thử** vẫn thao tác trên trang thật và dừng trước bước lưu.

Kiểm thử ngoại tuyến với `python -m unittest discover -s desktop -v`. Bài kiểm thử dùng thư mục tạm và tài khoản giả. Kiểm thử trình duyệt cần cài Chrome và Playwright.

## Các bản chạy riêng trước đây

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
