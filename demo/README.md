# Trang giả lập VBDLIS · Bắc Lũng

## Mở trên Chrome

Giải nén toàn bộ `Bac-Lung-demo.zip` và mở [bac-lung/index.html](bac-lung/index.html). Giữ nguyên thư mục `lib` và các tệp đi kèm. Trang hoạt động ngoại tuyến, không cần cài Python hoặc tiện ích Chrome.

- Chỉ nhập dữ liệu giả. Tài khoản mẫu ban đầu là `bl.chuyenvien`.
- Chọn **Thêm thửa đất** để thử nhập liệu. Thanh màu vàng có nút tạo hồ sơ ở bước 2 và bước 4, chuyển người xử lý và xóa trạng thái thử.
- Chọn **Thử CAPTCHA** để mở mảnh ghép và kéo bằng tay. Nhấn **Esc** hoặc **×** để đóng bản thử.
- Trạng thái giả lập nằm trong từng thẻ Chrome. Trang này không kết nối cổng nghiệp vụ. Mở trang không làm đổi chế độ hay cấu hình của ứng dụng chính.

## Chạy trên localhost

Nếu cần thử đường dẫn tiếp nhận với Python 3, mở terminal tại thư mục chứa `serve.py` và chạy `python serve.py`. Dừng bằng **Ctrl+C**. Máy chủ chỉ lắng nghe trên `127.0.0.1`.

| Mục đích | Địa chỉ |
| --- | --- |
| Trang chính | [Mở trang giả lập](http://127.0.0.1:8765/) |
| Trang tiếp nhận | [Mở biểu mẫu](http://127.0.0.1:8765/dc/TiepNhanHoSo?noext=1) |
| Mở sẵn mảnh ghép | [Thử kéo tay](http://127.0.0.1:8765/?captcha=1) |

Bản EXE khi nhấp đúp vẫn mở chế độ làm việc thật. Để thử giao diện ba địa bàn bằng dữ liệu giả, chạy `.\VBDLIS.exe --test` trong PowerShell tại thư mục chứa EXE và giữ nguồn **Mô phỏng**. Đây là chế độ mô phỏng nội bộ riêng với trang HTML.

## Nguồn và thư viện

- Biểu mẫu và hai mô-đun giả lập dựa trên [ThucTap · trang thử Bắc Lũng](https://github.com/HOANGGLEEE/ThucTap/tree/2e2d8cea28fdfd420eda680ef081434a484184ac/vbdlis-dien-nhanh/test). Bản dùng cho PR #2 bổ sung biểu mẫu thửa đất, điều chỉnh các trường, dùng tài nguyên cục bộ và bỏ bước nạp tiện ích.
- Phần thực hành dùng [SliderCaptcha](https://github.com/ArgoZhang/SliderCaptcha) với ảnh mẫu `Pic1.jpg` nhúng trong HTML. SliderCaptcha và Bootstrap Datepicker 1.10.0 dùng [Apache License 2.0](bac-lung/lib/Apache-2.0.txt).
- Các thư viện đi kèm gồm [jQuery 3.7.1](bac-lung/lib/jquery-LICENSE.txt), [Select2 4.0.13](bac-lung/lib/select2-LICENSE.txt) và [AutoNumeric 4.6.0](bac-lung/lib/autoNumeric-LICENSE.txt).
