# File Excel mẫu cho app VBDLIS Auto – Việt Yên (dữ liệu GIẢ)

Mọi họ tên, số giấy tờ, số TB, tờ/thửa trong thư mục này là **giả**. Không có dữ liệu thật của người dân.

| File | Dạng | Dùng khi |
|---|---|---|
| `viet-yen_mau_dung.xlsx` | 1 dòng / TB (cột Số TB, Chủ sử dụng, Thửa đất…) – app tự tạo ở nút «Tạo file mẫu» | Thử nạp file không lỗi cứng |
| `viet-yen_mau_co_loi.xlsx` | Như trên, cố ý có lỗi (trùng TB, năm sinh lệch CCCD, thiếu thửa, sai độ dài số giấy tờ) | Xem app báo lỗi thế nào |
| `tao_mau.py` | Script tạo lại 2 file trên (dùng chính `app_python/vbdlis_auto/tao_file_mau.py`) | Thêm trường hợp mới |

## Thử nhanh trong app

1. Chạy app (`python -m vbdlis_auto` trong `viet-yen/app_python/`).
2. Nạp `viet-yen_mau_dung.xlsx`, bấm **Kiểm tra** rồi chạy chế độ **Mô phỏng**.
3. **Không bấm Chạy chế độ Thật với file mẫu** – đây là dữ liệu giả.

Tạo lại ở gốc repo:

```powershell
python viet-yen/mau-excel/tao_mau.py
```

`.gitignore` chặn mọi `*.xlsx`, `*.pdf` (dữ liệu chạy thật); chỉ các file mẫu trong thư mục này được ngoại lệ.
**Không chép file dữ liệu thật vào đây.**
