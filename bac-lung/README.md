# VBDLIS Tự Động – Bắc Lũng

App nhập hồ sơ đất đai xã Bắc Lũng từ Excel vào VBDLIS (https://bgi.mplis.gov.vn).
Nghiệp vụ **giống bản Việt Yên** ([../viet-yen/](../viet-yen/)); chỉ khác bước **Lưu kho hồ sơ quét**.
Từ 03/12/2026 mỗi hồ sơ **1 Thông báo gộp mọi thửa** (như Việt Yên), Mô tả / Tên giấy tờ = tên file
`KH 2959.07498.<tờ>.<thửa>…`; các đợt trước đẩy Đơn đăng ký + **mỗi thửa 1 Thông báo** (`TBT <tờ>_<thửa>`).
App nhận cả hai kiểu thư mục.

- App: [app_python/](app_python/): cài đặt, chạy, build exe ở [app_python/README.md](app_python/README.md); chức năng ở
  [app_python/CHUC_NANG.md](app_python/CHUC_NANG.md).
- Excel + thư mục scan mẫu (dữ liệu giả): [mau-excel/](mau-excel/).
- Skill lập Excel Bắc Lũng: [../skills/](../skills/).

## Thư mục hồ sơ quét

Kiểu từ 03/12/2026 – mỗi hồ sơ một Thông báo gộp mọi thửa (chọn **thư mục đợt**):

```
<thư mục đợt>/
  <Thôn> <dd.mm>/TB <số>/                          thư mục app dùng
    KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf    nguyên đơn
    KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].TBXN.pdf   Thông báo đã ký, đóng dấu
  TB WORD - CÓ CHỮ KÝ (TB <đầu>-<cuối>)/TB <số>/   bản Word – app bỏ qua
  TB PDF - CÓ CHỮ KÝ VÀ DẤU (TB <đầu>-<cuối>)/TB <số>/   chỉ TBXN – app bỏ qua khi có thư mục thôn
```

- Tên file phải ghi đúng bộ thửa của hồ sơ. Tên quá 200 ký tự (tính cả `.pdf`) thì chia thành các bản tách
  **giống hệt nhau** (chép nguyên byte), mỗi bản một đoạn thửa: app chỉ đẩy 1 bản.
- Lưu kho: Mô tả / Tên giấy tờ = tên file bỏ `.pdf` (và `_signed`), vd `KH 2959.07498.57.40-57.41.TBXN`.
- Đường dẫn đầy đủ phải dưới 260 ký tự (giới hạn Windows) – thư mục sâu thì chép ra chỗ ngắn như `D:\HS`.

Kiểu các đợt trước – mỗi thửa một Thông báo:

```
<thư mục Thông báo>/
  TB <số>/
    DON DANG KY_<mã xã>_signed.pdf                 Đơn đăng ký (bản «_signed» được ưu tiên)
    CHUACOGIAY_<mã xã>_<tờ>_<thửa>-TB_signed.pdf   Thông báo của từng thửa
```

- File Thông báo thửa có thể để chung một thư mục (vd «Nội đồng»): app tìm theo tờ/thửa của hồ sơ.
- Tên ngắn cũng nhận: `DDK.pdf`, `TBT <tờ>_<thửa>.pdf` (như thư mục mẫu), `TBXN….pdf` (1 Thông báo chung).
- File không nhận ra loại thì bỏ qua, không đoán.

Chọn thư mục đợt (kiểu 03/12) hoặc thư mục Thông báo (kiểu cũ) ở hộp **2. Dữ liệu**; app tự bật giai đoạn 3 (Hoàn tất & trả hồ sơ) và báo TB nào thiếu file.
