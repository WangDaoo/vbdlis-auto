# File Excel mẫu cho app VBDLIS Auto (dữ liệu GIẢ)

Mọi họ tên, số giấy tờ, số TB, tờ/thửa trong thư mục này là **giả**. Không có dữ liệu thật của người dân.

| File / thư mục | Dạng | Dùng khi |
|---|---|---|
| `bac-lung_du-lieu-MAU.xlsx` | Sheet `DuLieu`, 19 cột, mỗi hồ sơ = 1 dòng `Người nộp` + `Chủ 1` + `Thửa 1…n` (đúng như skill `lap-excel-vbdlis-bac-lung` xuất). Sheet `HuongDan` giải thích từng cột | Xã Bắc Lũng |
| `bac-lung_thu-muc-scan-MAU/` | `TB <số>/DDK.pdf` + `TBT <tờ>_<thửa>.pdf` (mỗi thửa 1 file), PDF giả 1 trang | Chọn làm *Thư mục hồ sơ quét* để thử gán file |
| `viet-yen_mau_dung.xlsx` | 1 dòng / TB (cột Số TB, Chủ sử dụng, Thửa đất…) – app tự tạo ở nút «Tạo file mẫu» | Phường Việt Yên, không lỗi cứng |
| `viet-yen_mau_co_loi.xlsx` | Như trên, cố ý có lỗi (trùng TB, năm sinh lệch CCCD, thiếu thửa, sai độ dài số giấy tờ) | Xem app báo lỗi thế nào |
| `tao_mau.py` | Script tạo lại toàn bộ các file trên | Thêm trường hợp mới |

## Thử nhanh trong app

1. Chạy app (`python -m vbdlis_auto` trong `app_python/`).
2. Nạp `bac-lung_du-lieu-MAU.xlsx`, chọn thư mục `bac-lung_thu-muc-scan-MAU`, bấm **Kiểm tra**.
   Kết quả đúng: 3 TB, không lỗi ⛔; chỉ có ⚠ P09/P10 (PDF chưa ký số, không có file Giấy tờ) và 🔧 D02 (diện tích `120,5` → `120.5`).
3. **Không bấm Chạy chế độ Thật với file mẫu** – đây là dữ liệu giả.

## Thêm trường hợp mới

1. Mở `tao_mau.py`, thêm 1 khối `ho_so(...)` vào danh sách `HO_SO` (ghi `Trường hợp: …` ở đầu Ghi chú).
   Số giấy tờ giả theo quy ước: nam 1990 → `0000900000xx`, nữ 1995 → `0001950000xx`.
2. Chạy lại ở gốc repo:

   ```powershell
   python mau-excel/tao_mau.py
   ```

3. Nạp lại vào app, bấm **Kiểm tra**, xem đúng mã lỗi mong muốn.
4. Ghi trường hợp đó vào skill tương ứng trong `skills/` (mục lỗi đã gặp / cách xử lý).

`.gitignore` chặn mọi `*.xlsx`, `*.pdf` (dữ liệu chạy thật); chỉ các file mẫu trong thư mục này được ngoại lệ.
**Không chép file dữ liệu thật vào đây.**
