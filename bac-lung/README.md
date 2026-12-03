# VBDLIS Tự Động – Bắc Lũng

App nhập hồ sơ đất đai xã Bắc Lũng từ Excel vào VBDLIS (https://bgi.mplis.gov.vn).
Nghiệp vụ **giống bản Việt Yên** ([../viet-yen/](../viet-yen/)); chỉ khác bước **Lưu kho hồ sơ quét**:
Việt Yên đẩy Đơn đăng ký + 1 Thông báo, Bắc Lũng đẩy Đơn đăng ký + **mỗi thửa 1 Thông báo**.

- App: [app_python/](app_python/): cài đặt, chạy, build exe ở [app_python/README.md](app_python/README.md); chức năng ở
  [app_python/CHUC_NANG.md](app_python/CHUC_NANG.md).
- Excel + thư mục scan mẫu (dữ liệu giả): [mau-excel/](mau-excel/).
- Skill lập Excel Bắc Lũng: [../skills/](../skills/).

## Thư mục hồ sơ quét

```
<thư mục Thông báo>/
  TB <số>/
    DON DANG KY_<mã xã>_signed.pdf                 Đơn đăng ký (bản «_signed» được ưu tiên)
    CHUACOGIAY_<mã xã>_<tờ>_<thửa>-TB_signed.pdf   Thông báo của từng thửa
```

- File Thông báo thửa có thể để chung một thư mục (vd «Nội đồng»): app tìm theo tờ/thửa của hồ sơ.
- Tên ngắn cũng nhận: `DDK.pdf`, `TBT <tờ>_<thửa>.pdf` (như thư mục mẫu), `TBXN….pdf` (1 Thông báo chung).
- File không nhận ra loại thì bỏ qua, không đoán.

Chọn thư mục này ở hộp **2. Dữ liệu**; app tự bật giai đoạn 3 (Hoàn tất & trả hồ sơ) và báo TB nào thiếu file.
