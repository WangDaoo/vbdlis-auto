# Skill Claude Code dùng cho dự án VBDLIS Auto

Bản chép các skill trong `%USERPROFILE%\.claude\skills\` (đã làm sạch: không tài khoản thật, không họ tên / CCCD người dân, số biên nhận thật đã che `xxxxx`).

| Skill | Dùng khi |
|---|---|
| `ho-so-dat-dai-bac-lung/` | Nghiệp vụ hồ sơ đất đai xã Bắc Lũng: phân vai tài khoản; từ 03/12/2026 mỗi hồ sơ một TB gộp mọi thửa, thư mục ký số `<Thôn> <dd.mm>/TB <số>/KH 2959.07498.<tờ>.<thửa>….DDK.pdf + .TBXN.pdf` (đợt trước: `TB <số>/DDK.pdf + TBT <tờ>_<thửa>.pdf`); làm TB, Excel báo cáo nhập liệu, Lưu kho hồ sơ quét |
| `lap-excel-vbdlis-bac-lung/` | Lập file Excel `DuLieu` (19 cột) + thư mục scan cho app từ Excel tổng / thư mục chia theo chủ. Script ở `scripts/` |
| `vbdlis-nhap-don-chu-thua/` | Nhập đơn đăng ký (chủ, thửa) trên VBDLIS – tham chiếu mã nguồn ở `references/` |

Không đưa lên: `ho-so-dat-dai-viet-yen` (có họ tên, số thẻ người dân thật – chỉ giữ trên máy). Phần dùng chung của nó đã chép, đã thay tên, vào phụ lục của `ho-so-dat-dai-bac-lung`.

## Cài lên máy khác

```powershell
Copy-Item -Recurse -Force .\skills\* "$env:USERPROFILE\.claude\skills\" -Exclude README.md
```

## Cập nhật trường hợp mới

1. Sửa skill trên máy (`%USERPROFILE%\.claude\skills\<tên>\SKILL.md`) như bình thường.
2. Chép lại vào đây, **rà trước khi commit** (repo công khai):
   - không tên tài khoản VBDLIS thật (dùng `<tk-chuyen-vien>`, `<tk-lanh-dao>`), không mật khẩu / mã Google Authenticator;
   - không họ tên, CCCD, ngày sinh người dân (dùng `[người A]`, `NGUYỄN VĂN MẪU`, `0000900000xx`);
   - số biên nhận 15 chữ số thật → `7498120260xxxxx`.
3. Thêm dòng Excel mẫu cho trường hợp đó vào `mau-excel/tao_mau.py` (xem `mau-excel/README.md`).
