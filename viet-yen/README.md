# VBDLIS Tự Động (WinForms + Selenium) — bản thiết kế sơ khảo

> **Trạng thái:** bản mô tả ý tưởng (chưa có code). Đây là bản dựng lại tiện ích Chrome
> `vbdlis-dien-nhanh` (thư mục `08_VBDLIS_DIEN_NHANH`, bản 1.22.0) thành **ứng dụng Windows riêng**:
> đọc dữ liệu từ **Excel .xlsx**, tự mở Chrome bằng **Selenium** (không cần cài tiện ích),
> chạy **nhiều luồng ẩn**, dữ liệu **phải qua kiểm tra chuẩn** mới được chạy, hồ sơ lỗi thì
> **bỏ qua, làm hồ sơ khác**, lỗi ghi vào **một cột riêng** trong file kết quả.
>
> Mọi tên, số giấy tờ, số TB trong tài liệu này là **dữ liệu giả** (NGUYỄN VĂN GIẢ, TB 9101–9104).
>
> **Cập nhật 29/11/2026:** đã có ứng dụng Python chạy được (v0.2.0) – xem tình trạng ở [TOM_TAT_DU_AN.md](TOM_TAT_DU_AN.md).
>
> **Cập nhật 03/12/2026 – repo tách 2 thư mục:** đây là bản **Việt Yên** (code cũ commit `5c1cca9` + phần giải CAPTCHA),
> app ở [app_python/](app_python/) (chạy `python -m vbdlis_auto`), Excel mẫu ở [mau-excel/](mau-excel/).
> Bản **Bắc Lũng** ở [../bac-lung/](../bac-lung/); skill Claude Code ở [../skills/](../skills/).

---

## Mục lục

1. [Mục tiêu và phạm vi](#1-mục-tiêu-và-phạm-vi)
2. [Trả lời nhanh: 2 tab trong 1 hồ sơ Chrome có chạy được không?](#2-trả-lời-nhanh-2-tab-trong-1-hồ-sơ-chrome-có-chạy-được-không)
3. [Kiến trúc tổng thể](#3-kiến-trúc-tổng-thể)
4. [Dữ liệu vào: file .xlsx (1 TB = 1 dòng)](#4-dữ-liệu-vào-file-xlsx-1-tb--1-dòng)
5. [Cổng kiểm tra dữ liệu — "không chuẩn thì không cho chạy"](#5-cổng-kiểm-tra-dữ-liệu--không-chuẩn-thì-không-cho-chạy)
6. [Luồng nghiệp vụ → các bước Selenium](#6-luồng-nghiệp-vụ--các-bước-selenium)
7. [Chạy ẩn nhiều luồng](#7-chạy-ẩn-nhiều-luồng)
8. [Chính sách lỗi — bỏ hồ sơ, làm hồ sơ khác](#8-chính-sách-lỗi--bỏ-hồ-sơ-làm-hồ-sơ-khác)
9. [File kết quả và cột Lỗi](#9-file-kết-quả-và-cột-lỗi)
10. [Đăng nhập và bảo mật](#10-đăng-nhập-và-bảo-mật)
11. [Giao diện WinForms](#11-giao-diện-winforms)
12. [Công nghệ và cấu trúc solution](#12-công-nghệ-và-cấu-trúc-solution)
13. [Các điểm dễ gãy trên trang VBDLIS](#13-các-điểm-dễ-gãy-trên-trang-vbdlis)
14. [Lộ trình làm (MVP)](#14-lộ-trình-làm-mvp)
15. [Câu hỏi còn mở](#15-câu-hỏi-còn-mở)

---

## 1. Mục tiêu và phạm vi

| | Tiện ích Chrome hiện tại (1.22.0) | App mới (đề xuất) |
|---|---|---|
| Khởi động | Người dùng mở Chrome của mình, đăng nhập, bật bảng tiện ích | Mở app `.exe` → app tự bật Chrome qua Selenium |
| Dữ liệu | JSON / CSV (tab) / .xlsx (nhánh `ban-may-1.20`) | **.xlsx** (chính), CSV UTF-8 cùng cột (phụ) |
| Song song | Nhiều tab trong 1 Chrome, chia TB bằng "giữ chỗ" (lease 3 phút) — **bị văng trên trang thật** | **N trình duyệt ẩn**, mỗi luồng một Chrome riêng, chia TB trong bộ nhớ app |
| Kiểm dữ liệu | Cảnh báo cột "Cần xem", vẫn nạp được | **Chặn**: còn lỗi cứng là không bấm Chạy được |
| Khi gặp lỗi | Dừng "ting" chờ người dùng, hoặc ⏸ tạm hoãn một số lỗi đã biết | **Không dừng**: ghi lỗi, dọn trình duyệt, sang hồ sơ kế tiếp |
| Báo cáo | Bảng trong panel + `tb-loi-vbdlis-….csv` | File `…_ketqua_<giờ>.xlsx` có cột **Trạng thái**, **Lỗi**, **Cảnh báo** |

**Phạm vi bản đầu:** chỉ vai trò **Chuyên viên** (Tiếp nhận → Nhập đơn → chuyển Lãnh đạo → quy trình 5 tác vụ → Trả hồ sơ).
Vai trò **Lãnh đạo** để sau (xem §14), vì Lãnh đạo không có dữ liệu TB và hiện cũng chưa chia việc được.

**Giữ nguyên mọi quy tắc nghiệp vụ đã chốt của tiện ích:**

- Không bao giờ điền **Ngày sinh, Ngày cấp, Ngày hết hạn**.
- Họ tên chủ theo **thẻ CCCD/Căn cước**; địa chỉ mọi ô theo **mục 1c của TBXN**.
- MĐSD `ONT`, `ONT+CLN`, `CLN+ONT` → điền **ODT**; đất ODT: thời hạn **"Lâu dài"**, nguồn gốc "có thu tiền sử dụng đất";
  đất khác: **"50 năm"**, nguồn gốc "Công nhận QSDĐ như giao đất không thu tiền…".
- Quy trình `XA_KH2959`; Điều kiện cấp giấy "Chưa đủ điều kiện cấp giấy"; tích "Đăng ký lần đầu".
- Số biên nhận dạng `KH 2959.07777.<tờ>.<thửa>[-<tờ>.<thửa>…]`, thứ tự theo STT trong TBXN, **khớp đúng 1 TB**.
- **Kết ISO mặc định TẮT** (người dùng tự làm), chỉ bật bằng tùy chọn "Tự Kết ISO".
- Không bao giờ bấm **Xóa / Xóa hồ sơ / Hủy hồ sơ**.

---

## 2. Trả lời nhanh: 2 tab trong 1 hồ sơ Chrome có chạy được không?

**Ngắn gọn: KHÔNG.** Người dùng đã chạy thật (26/11/2026): **2 tab nhập liệu chung 1 hồ sơ Chrome bị lỗi văng.**
Ngược lại, **nhiều hồ sơ Chrome, mỗi hồ sơ 1 tab, cùng 1 tài khoản Chuyên viên thì chạy ổn.**

> **Thực tế đã biết (người dùng xác nhận 26/11/2026):**
>
> | Cách chạy | Kết quả trên VBDLIS thật |
> |---|---|
> | Nhiều hồ sơ Chrome, mỗi hồ sơ 1 tab, cùng 1 tài khoản CV | ✅ chạy nhiều đơn cùng lúc không lỗi → máy chủ cho **nhiều phiên** cùng tài khoản |
> | 2 tab nhập liệu trong **cùng 1** hồ sơ Chrome (chung cookie = chung phiên) | ❌ **lỗi văng** |
>
> Kết luận: đơn vị song song an toàn là **phiên đăng nhập** (= hồ sơ Chrome), **không phải tab**. Đây đúng là mô
> hình app Selenium dùng (§7).

- 2 tab trong cùng 1 hồ sơ Chrome dùng **chung cookie = chung phiên**. Lỗi văng khớp với giả thuyết máy chủ giữ
  "trạng thái làm việc" theo phiên — tab này mở/lưu hồ sơ làm hỏng trạng thái của tab kia. Code phía trình duyệt
  (giữ chỗ, khóa TB) **không sửa được** chuyện này vì nó nằm ở máy chủ.
- **Hệ quả cho tiện ích 1.22.0** (bản chuyển nhiều tab đang `git add` trong `08_VBDLIS_DIEN_NHANH`, chưa commit):
  chế độ "nhiều tab tự động trong 1 Chrome" **không dùng được trên trang thật**. Cách đúng với tiện ích là
  **mỗi hồ sơ Chrome 1 tab tự động**; muốn song song thì mở thêm hồ sơ Chrome.

Các nguyên nhân có thể (giữ lại để ghi lỗi, không còn là câu hỏi mở):

| # | Rủi ro | Hậu quả có thể gặp |
|---|---|---|
| R1 | Máy chủ giữ "trạng thái làm việc" theo phiên (hồ sơ đang mở, bộ lọc danh sách…) | Tab A mở hồ sơ, tab B đổi hồ sơ → tab A lưu nhầm hoặc văng |
| R2 | Vai trò Lãnh đạo chưa có giữ chỗ | 2 tab Lãnh đạo cùng mở 1 hồ sơ |
| R3 | Máy chủ có cờ "hồ sơ đang được mở/khóa" | Tab thứ 2 bị báo lỗi khi mở hồ sơ |
| R4 | 2 tab cùng bấm Lưu hồ sơ gần như cùng lúc | "Số biên nhận đã được sử dụng cho hồ sơ khác" |
| R5 | Ô tìm của Danh sách hồ sơ lọc phía máy chủ theo phiên | Tab này gõ SBN làm đổi kết quả tab kia |

**Đã kiểm trên trang thật:**

1. ✅ **Đa phiên** (nhiều hồ sơ Chrome, cùng tài khoản): chạy được. Nếu VBDLIS đổi chính sách thì kiểm lại bằng
   cách đăng nhập cùng tài khoản ở hồ sơ Chrome thứ hai rồi quay lại phiên thứ nhất chuyển trang — xem có bị đưa
   về trang đăng nhập không.
2. ❌ **2 tab cùng 1 hồ sơ Chrome:** lỗi văng. Không thử thêm.

**Với app Selenium:** mỗi luồng là **một Chrome riêng, một thư mục hồ sơ riêng, một phiên đăng nhập riêng, đúng
một tab** — đúng cách đã chạy ổn, tránh hẳn cách bị văng. Vì vậy **1 tài khoản Chuyên viên chạy được nhiều luồng**.
App **cấm** mở tab thứ hai trong một worker và **cấm** hai worker dùng chung thư mục hồ sơ (§7). Rủi ro còn lại là
**2 luồng đụng cùng một hồ sơ / cùng thửa** — app chặn bằng hàng chờ chia TB (§7) và kiểm tra D07.

---

## 3. Kiến trúc tổng thể

```
┌──────────────────────────── App WinForms (.NET 8) ────────────────────────────┐
│                                                                                │
│  [Chọn file .xlsx] ─► ExcelReader ─► List<HoSo> ─► Validator ──┐              │
│                                                                 │              │
│                     ┌──────── Lỗi cứng > 0 ────────────────────┤              │
│                     ▼                                           ▼ 0 lỗi cứng   │
│              Bảng lỗi (không cho Chạy)                    JobQueue (chia TB)   │
│                                                          ┌──────┼──────┐       │
│                                                          ▼      ▼      ▼       │
│                                                     Worker 1  Worker 2 … N     │
│                                                     (Chrome ẩn, profile riêng) │
│                                                          │      │      │       │
│                                                          └──────┼──────┘       │
│                                                                 ▼              │
│                                       StateStore (SQLite) ◄─ kết quả từng bước │
│                                                                 │              │
│                                                                 ▼              │
│                                    ResultExporter ─► …_ketqua_<giờ>.xlsx       │
│                                                       + logs\ + anh-loi\        │
└────────────────────────────────────────────────────────────────────────────────┘
```

Nguyên tắc:

- **File gốc không bao giờ bị sửa.** Kết quả luôn ghi ra file mới.
- **StateStore** (SQLite cạnh file dữ liệu) lưu trạng thái từng TB qua nhiều ngày — vì một TB đi qua 3 giai đoạn
  cách nhau (chờ Lãnh đạo ký). Mở lại app với cùng file → app biết TB nào đang ở đâu.
- Mỗi Worker chỉ làm **một TB tại một thời điểm**, chạy hết các bước của giai đoạn đang làm, rồi xin TB tiếp.

---

## 4. Dữ liệu vào: file .xlsx (1 TB = 1 dòng)

Dùng đúng định dạng đã làm ở nhánh `ban-may-1.20` (`excel.js`), để file đang dùng cho tiện ích dùng lại được.

### 4.1 Các cột

| Cột | Bắt buộc | Nội dung | Ví dụ (giả) |
|---|---|---|---|
| **Số TB** | ✔ | Số thông báo, duy nhất trong file | `9101` |
| **Số biên nhận** | ✔ | `KH 2959.07777.<tờ>.<thửa>[-…]` | `KH 2959.07777.12.345` |
| **Địa chỉ** | ✔ | Địa chỉ tài sản (mục 1c TBXN) | `Thôn Giả, phường Việt Yên` |
| **Người nộp** | – | `HỌ TÊN; số giấy tờ; đc: địa chỉ`. Trống = lấy chủ thứ nhất | |
| **Chủ sử dụng** | ✔ | Mỗi người **một dòng trong ô** (Alt+Enter) | xem 4.2 |
| **Thửa đất** | ✔ | Mỗi thửa **một dòng trong ô** | xem 4.2 |
| **MĐSD chung** | – | Dùng khi thửa không ghi riêng | `CLN` |
| **Thời hạn chung** | – | Mặc định theo MĐSD | |
| **Nguồn gốc chung** | – | Mặc định theo MĐSD | |
| **File hồ sơ** | ✔ (khi chạy giai đoạn C) | Mỗi dòng một đường dẫn, tiền tố `DDK:` / `TBXN:` | `DDK: D:\HoSo\9101\DDK.pdf` |
| **Ghi chú** | – | Tự do | |

Tên cột được nhận theo kiểu không dấu, không phân biệt hoa thường (giống `excel.js`: `so tb`, `bien nhan`, `chu`, `thua`…).
Sheet ưu tiên có tên `TB`, `Du lieu`, `Data`, `Ho so`, `Danh sach`; hàng tiêu đề tìm trong 15 hàng đầu.

### 4.2 Cách viết ô nhiều dòng

**Chủ sử dụng** — mỗi người một dòng: `HỌ TÊN; số CCCD; năm sinh; Nam/Nữ; loại giấy tờ; nơi cấp; đc: địa chỉ riêng`

```
NGUYỄN VĂN GIẢ; 000090000001; 1990; Nam
TRẦN THỊ GIẢ; 000195000002; 1995; Nữ
```

(Số giả: mã tỉnh `000` không tồn tại; chữ số 4–6 vẫn đúng quy tắc giới tính/năm sinh để test kiểm tra C08.)

**Thửa đất** — mỗi thửa một dòng: `<tờ>.<thửa>; diện tích; MĐSD; thời hạn; đc: địa chỉ riêng; ng: nguồn gốc riêng`

```
12.345; 150.5; ONT
12.346; 820; CLN
```

→ Số biên nhận của TB này phải là `KH 2959.07777.12.345-12.346` (đúng thứ tự dòng thửa).

### 4.3 CSV

Chấp nhận CSV **UTF-8** (có hoặc không BOM) với **đúng các cột ở 4.1**, đi qua **cùng một bộ kiểm tra**.
Không nhận CSV dạng cũ "mỗi dòng một người/một thửa" (cột `Dòng`) của tiện ích — nếu cần, làm công cụ chuyển đổi riêng.

---

## 5. Cổng kiểm tra dữ liệu — "TB sai/thiếu thì bỏ, app chỉ nhập TB đủ dữ liệu"

Bấm **Kiểm tra** (hoặc tự chạy khi mở file) → bảng kết quả kiểm tra. Mỗi vấn đề có **mã**, **mức**, **TB**, **vị trí**, **lời nhắn**.

| Mức | Ý nghĩa | Ảnh hưởng nút **Chạy** |
|---|---|---|
| ⛔ **Lỗi cứng** | Dữ liệu sai/thiếu, chạy sẽ nhập sai | **Bỏ qua TB đó** (không mở trên VBDLIS); các TB khác vẫn chạy |
| 🔧 **Tự chuẩn hóa** | App sửa được chắc chắn (vd CCCD mất số 0 đầu) | Cho chạy; ghi lại vào cột **Cảnh báo** |
| ⚠ **Cảnh báo** | Không chắc là sai | Cho chạy; ghi vào cột **Cảnh báo** |

> **TB có lỗi cứng luôn bị bỏ qua** (quyết định của người dùng 27/11/2026): mọi cột Excel được kiểm tra trước khi chạy,
> app chỉ nhập TB đủ dữ liệu. TB bị bỏ hiện «✗ Bỏ qua (lỗi Excel)» trong bảng, lý do ở cột «Vấn đề» và file kết quả.
> Nút Chạy chỉ bị khóa khi lỗi ở **cấp file** (§5.1) hoặc **mọi** TB đều lỗi. Không còn chế độ nghiêm ngặt / ô tick.

### 5.1 Cấp file

| Mã | Điều kiện | Lời nhắn |
|---|---|---|
| F01 | File `.xls` đời cũ | File .xls đời cũ – mở bằng Excel rồi Lưu thành Excel Workbook (.xlsx) |
| F02 | Không thấy hàng tiêu đề có cột Số TB | Không thấy hàng tiêu đề – dùng file mẫu |
| F03 | Thiếu cột bắt buộc | Thiếu cột "<tên cột>" |
| F04 | File đang mở/khóa bởi Excel | File đang mở trong Excel – đóng lại rồi nạp |
| F05 | Có cột tên Ngày sinh / Ngày cấp / Ngày hết hạn | File có cột Ngày sinh/Ngày cấp/Ngày hết hạn – app không nhập các trường này, xóa cột đi (⚠) |

### 5.2 Cấp TB

| Mã | Mức | Điều kiện | Lời nhắn |
|---|---|---|---|
| T01 | ⛔ | Số TB trống | Hàng <n>: thiếu số TB |
| T02 | ⛔ | Số TB trùng trong file | TB <x>: số TB bị trùng ở hàng <n> |
| T03 | ⛔ | Số biên nhận trống | TB <x>: thiếu Số biên nhận |
| T04 | ⛔ | Sai mẫu `KH 2959.07777.<tờ>.<thửa>…` | TB <x>: Số biên nhận sai định dạng |
| T05 | ⛔ | Cặp tờ.thửa trong SBN ≠ danh sách thửa (số lượng/thứ tự) | TB <x>: Số biên nhận không khớp danh sách thửa |
| T06 | ⛔ | SBN trùng với TB khác | TB <x>: Số biên nhận trùng với TB <y> |
| T07 | ⛔ | Thiếu địa chỉ tài sản | TB <x>: thiếu địa chỉ tài sản |
| T08 | ⛔ | Không có chủ / không có thửa | TB <x>: chưa có chủ sử dụng / chưa có thửa nào |
| T09 | ⛔ | Người nộp thiếu họ tên, số giấy tờ hoặc địa chỉ (sau khi lấy mặc định từ chủ 1) | TB <x>: thiếu <trường> người nộp |
| T10 | ⛔ | Số TB không phải 1–7 chữ số | TB <x>: số TB phải là số |
| T11 | ⛔ | Địa chỉ tài sản quá ngắn (< 5 ký tự) hoặc không có chữ | TB <x>: địa chỉ tài sản quá ngắn / không có chữ |
| T12 | ⛔ | Dòng nối tiếp ghi Số biên nhận / Địa chỉ / Người nộp / MĐSD / Thời hạn / Nguồn gốc chung **khác** dòng đầu | TB <x>: hàng <n> ghi <cột> khác hàng <m> – mỗi TB chỉ 1 giá trị |
| — | | Người nộp ghi riêng được kiểm **như chủ sử dụng** (C02–C08, C11–C14) | TB <x> Người nộp: … |

### 5.3 Từng chủ sử dụng

| Mã | Mức | Điều kiện | Lời nhắn |
|---|---|---|---|
| C01 | ⛔ | Thiếu họ tên | TB <x> Chủ <n>: thiếu họ tên |
| C02 | ⛔ | Số giấy tờ không phải 9 hoặc 12 chữ số | TB <x> Chủ <n>: số giấy tờ phải có 9 hoặc 12 chữ số |
| C03 | ⛔ | Ô số bị Excel đổi dạng số mũ (`2.4E+11`) | TB <x> Chủ <n>: số giấy tờ bị đổi dạng số mũ – định dạng ô là Văn bản rồi gõ lại |
| C04 | 🔧 | CCCD có 11 chữ số (Excel bỏ số 0 đầu) | TB <x> Chủ <n>: đã thêm số 0 đầu → <số mới> |
| C05 | ⛔ | CMND 9 số mà thiếu năm sinh hoặc giới tính | TB <x> Chủ <n>: CMND 9 số không suy được năm sinh/giới tính – ghi rõ |
| C06 | ⛔ | Năm sinh không phải 4 chữ số hợp lý | TB <x> Chủ <n>: năm sinh không hợp lệ |
| C07 | ⛔ | Giới tính khác `Nam`/`Nữ` | TB <x> Chủ <n>: giới tính phải là Nam hoặc Nữ |
| C08 | ⛔ | Năm sinh / giới tính lệch với CCCD 12 số | TB <x> Chủ <n>: năm sinh <y> không khớp CCCD (CCCD cho <w>) |
| C09 | ⛔ | Số CCCD trùng 2 lần trong cùng TB | TB <x>: số giấy tờ <z> ghi 2 lần |
| C10 | ⛔ | Thiếu địa chỉ (và địa chỉ tài sản cũng trống) | TB <x> Chủ <n>: thiếu địa chỉ |
| C11 | ⛔ | Còn phần app không đọc được (vd địa chỉ thiếu «đc:») | TB <x> Chủ <n>: có <k> phần không đọc được (vd "…") |
| C12 | ⛔ | Họ tên có chữ số hoặc chỉ 1 chữ | TB <x> Chủ <n>: họ tên có chữ số / chỉ có 1 chữ |
| C13 | ⛔ | Ghi loại CCCD/CC nhưng số chỉ 9 chữ số | TB <x> Chủ <n>: CCCD phải 12 số |
| C14 | ⛔ | CCCD 12 số cho năm sinh ngoài khoảng hợp lý (chữ số thế kỷ sai) | TB <x> Chủ <n>: số CCCD không hợp lệ |

Ngoại lệ đã biết của tiện ích (số CCCD thay thế cho chủ chỉ có CMND — không suy năm sinh/giới tính) được giữ
trong **danh sách ngoại lệ** ở file cấu hình, không viết cứng trong code.

### 5.4 Từng thửa

| Mã | Mức | Điều kiện | Lời nhắn |
|---|---|---|---|
| D01 | ⛔ | Thiếu số tờ / số thửa | TB <x> Thửa <n>: thiếu số tờ/số thửa |
| D02 | ⛔ | Thiếu diện tích hoặc không phải số | TB <x> Thửa <n>: diện tích "<z>" không phải số |
| D03 | ⛔ | Diện tích mơ hồ `1.225` hoặc `1,225` | TB <x> Thửa <n>: không rõ dấu là hàng nghìn hay thập phân – ghi 1225 hoặc 1.2 |
| D04 | ⛔ | Thiếu MĐSD (cả riêng lẫn chung) | TB <x> Thửa <n>: thiếu mục đích sử dụng |
| D05 | 🔧 | MĐSD `ONT`/`ONT+CLN`/`CLN+ONT` | TB <x> Thửa <n>: MĐSD sẽ điền ODT, thời hạn Lâu dài |
| D06 | ⛔ | Tờ.thửa ghi 2 lần trong cùng TB | TB <x>: thửa <tờ>.<thửa> ghi 2 lần |
| D07 | ⛔ | Tờ.thửa đã có ở TB khác trong file | TB <x>: thửa <tờ>.<thửa> đã có ở TB <y> – kẻo nhập 2 lần |
| D08 | ⛔ | Ô thửa còn phần app không đọc được | TB <x> Thửa <n>: có <k> phần không đọc được |
| D09 | ⛔ | Diện tích ≤ 0 | TB <x> Thửa <n>: diện tích phải lớn hơn 0 |
| D10 | ⛔ | MĐSD sai dạng (không phải mã chữ như LUC, BHK, ONT+CLN) | TB <x> Thửa <n>: MĐSD sai dạng |
| D11 | ⚠ | MĐSD đúng dạng nhưng không có trong danh mục app biết | TB <x> Thửa <n>: MĐSD lạ – kiểm lại |
| D12 | ⛔ | Thời hạn sai dạng (đúng: `Lâu dài`, `50 năm`, `31/12/2070`, `Đến ngày 31/12/2070`); đất ở bỏ qua | TB <x> Thửa <n>: thời hạn sai dạng |
| D13 | ⛔ | Nguồn gốc quá ngắn (< 8 ký tự) hoặc không có chữ | TB <x> Thửa <n>: nguồn gốc không rõ |
| D01 | ⛔ | (bổ sung) số tờ / số thửa bằng 0 | TB <x> Thửa <n>: số tờ/thửa phải > 0 |

### 5.5 File hồ sơ quét (chỉ khi bật giai đoạn C — Lưu kho hồ sơ quét)

| Mã | Mức | Điều kiện | Lời nhắn |
|---|---|---|---|
| P01 | ⛔ | Thiếu file `DDK:` hoặc `TBXN:` | TB <x>: thiếu file Đơn đăng ký / TBXN |
| P02 | ⛔ | File không tồn tại hoặc không phải .pdf | TB <x>: không thấy file <đường dẫn> |
| P03 | ⛔ | Đường dẫn ≥ 260 ký tự | TB <x>: đường dẫn quá dài – chuyển thư mục lên nông hơn |
| P04 | ⚠ | Tên file không chứa tờ.thửa của TB | TB <x>: tên file không giống bộ thửa của TB, kiểm lại |

> App **không** kiểm được chữ ký số trong PDF ở bản đầu; nếu VBDLIS báo "tập tin … chưa được ký số" thì TB đó
> được ghi lỗi `W-KYSO` và bỏ qua (§8).

---

## 6. Luồng nghiệp vụ → các bước Selenium

Một TB đi qua 3 **giai đoạn**; mỗi lần bấm **Chạy**, người dùng chọn giai đoạn nào được làm (mặc định: A + B).

| Giai đoạn | Từ trạng thái | Việc làm | Tới trạng thái |
|---|---|---|---|
| **A. Tiếp nhận** | ○ chưa | Tiếp nhận hồ sơ, chuyển "2. Chuyên viên" | ○ (mốc `tiepNhan`, `chuyenCV`) |
| **B. Nhập đơn** | ○ đã tiếp nhận | Nhập đơn đăng ký, chuyển "3. Lãnh đạo UBND xã" | ◐ (mốc `nhapDon`, `chuyenLD`) |
| **C. Hoàn tất** | ◐ và Lãnh đạo đã trả về | Quy trình 5 tác vụ, chuyển "5. Trả kết quả", Trả hồ sơ | ✓ (mốc `traHoSo`) |

### 6.1 Giai đoạn A — Tiếp nhận

1. Mở màn hình Tiếp nhận hồ sơ; kiểm **trang trống** (không còn hồ sơ cũ), không có cửa sổ con đang mở.
2. Chọn Phường/Xã, Quy trình `XA_KH2959`, điền Số biên nhận.
3. **+ Thêm thửa đất** → điền thửa **đầu tiên** (các thửa còn lại nhập ở giai đoạn B) → Lưu.
   - "THÔNG BÁO – Thửa đất đã tồn tại" (1 nút ĐỒNG Ý) → Đồng ý → đóng cửa sổ thửa bằng Hủy bỏ/Đóng/× (không lưu)
     → ghi bỏ qua thửa đó → thử thửa kế tiếp (giống tiện ích 1.21.2; **chưa xác nhận kỹ trên trang thật**).
     **Mọi thửa** đều báo đã tồn tại → lỗi `W-THUA-TONTAI`, bỏ TB (có thể hồ sơ đã được tiếp nhận ở nơi khác).
   - Hộp "Cập nhật địa chỉ tài sản" → Đồng ý.
4. Điền Người nộp, Số giấy tờ, Địa chỉ. **Đối chiếu** lại bảng thửa trên trang với dữ liệu.
5. **Lưu hồ sơ** ⚠ → hộp "XÁC NHẬN THÊM MỚI HỒ SƠ – Bạn có thật sự muốn thêm mới hồ sơ hay không?" → Đồng ý →
   chờ toast "Lưu hồ sơ thành công" và màn hình hồ sơ (có `a#btnXuLyHoSo`).
   - "Số biên nhận … đã được sử dụng cho hồ sơ khác" (đúng SBN của TB) → hồ sơ **đã có** trên VBDLIS: không tiếp nhận
     lại, bấm Đồng ý hộp báo, ghi `⚠ Cần kiểm tra tay` mã `W-SBN-DUNG` (tiện ích 1.20 coi là ◐; app không biết hồ sơ
     đang ở bước nào nên để người dùng xem).
6. `a#btnXuLyHoSo` → cửa sổ Quy trình → tích **Đã xử lý** "Tiếp nhận hồ sơ" → **Chuyển tiếp**.
7. Cửa sổ Chọn người: kiểm bước **"2. Chuyên viên (Tiếp theo)"**, chọn đúng tài khoản cấu hình, **đúng 1 dòng
   được chọn** → **Thực thi** ⚠ *(nút không đảo ngược — xem §8.3)*.

### 6.2 Giai đoạn B — Nhập đơn đăng ký

1. Mở hồ sơ → Xử lý hồ sơ → tác vụ **Nhập đăng ký** → cửa sổ `#mdlRemoteForm` (vmodule `nhapDangKy`).
2. Đọc **Mã đơn** → phải khớp SBN của TB, không khớp → lỗi `W-MADON`, bỏ TB.
3. Điều kiện cấp giấy, tích Đăng ký lần đầu.
4. Từng chủ: `#btnThemChuSuDung` → Cá nhân → điền (không điền Ngày sinh/Ngày cấp/Ngày hết hạn) → Lưu.
   "Giấy tờ tùy thân đã tồn tại" → Đồng ý.
5. Từng thửa: `#btnThemTaiSan` → Thửa đất → điền số thửa, số tờ, diện tích (3 ô), DT pháp lý, MĐSD, nguồn gốc,
   thời hạn, địa chỉ → Lưu. "Thửa đã tồn tại" → Đồng ý, bỏ qua thửa đó.
6. **Phiếu đối chiếu:** đọc lại cây `#treeChuSuDung` và `#treeTaiSan`, so từng ô với dữ liệu. Có ô lệch → lỗi
   `W-DOICHIEU` (liệt kê ô lệch), **không** bấm Lưu thông tin đăng ký.
7. `#btnLuuDangKyThongTinDangK` (Lưu thông tin đăng ký) → toast "Cập nhật đơn đăng ký thành công" →
   cùng nút (Hoàn tất) → toast "Lưu đơn đăng ký thành công" → Đóng.
8. Tích Đã xử lý "Nhập đăng ký" + "Giấy tờ đính kèm" → Chuyển tiếp → bước **"3. Lãnh đạo UBND xã (Tiếp theo)"**
   → chọn tài khoản Lãnh đạo → **Thực thi** ⚠ → TB thành ◐.

### 6.3 Giai đoạn C — Quy trình 5 tác vụ (sau khi Lãnh đạo trả về)

1. Danh sách hồ sơ thụ lý → gõ SBN → 🔍 → **đọc lại khung "Thông tin hồ sơ"** phải đúng SBN (vì tìm theo "chứa chữ":
   `12.345` có thể ra `12.345-12.346`). Không thấy hồ sơ → TB vẫn chờ Lãnh đạo → ghi `Chờ LĐ`, **không phải lỗi**.
2. **Tác vụ 2 — Cập nhật dữ liệu pháp lý:** tab "Thông tin sau biến động" → dòng Đơn đăng ký (Mã đơn khớp) →
   Thực hiện → Đồng ý → toast thành công.
   "Không thể cập nhật dữ liệu pháp lý" → lỗi `W-PHAPLY`, bỏ TB.
3. **Tác vụ 3 — Lưu kho hồ sơ quét** (`#mdlRemoteForm`, vmodule `luukhohosoquetv2`): Xử lý tác vụ → chờ
   `#lstDonDangKy .dondangky-item.selected` có Mã đơn khớp TB → với **mỗi** loại ("Đơn đăng ký", "Thông báo xác nhận
   kết quả đăng ký"): nút **+** `#btnAddHoSoQuet` (cửa sổ "Hồ sơ quét") → **Thêm tập tin** `#btnAddFileHoSoQuet`
   (cửa sổ "Thông tin hồ sơ quét") → chọn `select[name=loaiHoSoQuet]`, điền `moTa` và `tenGiayTo` bằng tên loại →
   `#btnLuuHoSoQuet`. Bảng `#tbDanhSachFile`: mỗi dòng có `input[type=file][data-id]` ẩn → app gửi đường dẫn file
   bằng `SendKeys` vào ô đó (không mở hộp chọn file) → `#btnUploadFile` → cuối cùng `#btnCapNhatHoSoQuet` →
   "Cập nhật thành công!" → Đóng → tích Đã xử lý. "chưa được ký số" → lỗi `W-KYSO`, bỏ TB.
   *(Cách gửi file bằng SendKeys vào ô ẩn là điểm phải thử sớm ở M1/M4 — trang có thể chỉ nhận file qua sự kiện của nút.)*
4. **Kết ISO** — chỉ khi bật "Tự Kết ISO": Thực hiện → cảnh báo "chưa đáp ứng liên kết 3 khối…" → Đồng ý →
   hộp xác nhận chính → Đồng ý. Tắt (mặc định) → TB dừng ở trạng thái `Chờ Kết ISO tay`.
5. Đủ 5 tích → Chuyển tiếp **"5. Trả kết quả (Tiếp theo)"** → **Thực thi** ⚠.
6. Trang về Danh sách hồ sơ thụ lý → bấm lại dòng hồ sơ (kiểm lại khung Thông tin hồ sơ đúng SBN) →
   `a#btnXuLyHoSo` → cửa sổ Quy trình có "Kết ISO" + "Trả hồ sơ" → **Xử lý tác vụ** của Trả hồ sơ → **Thực hiện** →
   hộp "Bạn có thật sự muốn trả hồ sơ hay không?" → Đồng ý ⚠ → chờ hết "Đang xử lý..." (tối đa 5 phút) → TB ✓.

### 6.4 Kỹ thuật điền ô (port từ `page-setter.js`)

Không dùng `SendKeys` cho ô có mặt nạ — gọi API thư viện qua `IJavaScriptExecutor`:

| Loại ô | Cách gán |
|---|---|
| AutoNumeric | `AutoNumeric.getAutoNumericElement(el).set(v)` + `change` |
| Kendo NumericTextBox / DatePicker | `$(el).data('kendoNumericTextBox').value(v)` + `change` |
| inputmask | `el.inputmask.setValue(v)` |
| select2 | `$(el).val(v).trigger('change')` + sự kiện `select2:select` |
| Ô thường | setter gốc `HTMLInputElement.prototype.value` + sự kiện `input`, `change` |

Sau mỗi ô: đọc lại giá trị trên trang để xác nhận, nghỉ ~150 ms. Chờ AJAX: đợi `.k-loading-mask` biến mất
(không chỉ `document.readyState`). Nhận diện hộp thoại: `.modal.in/.show, [role=dialog], .k-window, .jconfirm,
.bootbox, .swal2-popup`, cửa sổ trên cùng xác định bằng `elementFromPoint` (Quy trình z-index 1050 bị Nhập đơn
1060 che).

---

## 7. Chạy ẩn nhiều luồng

**Sự thật kỹ thuật:** một `ChromeDriver` chỉ điều khiển được **một tab tại một thời điểm** và không an toàn khi gọi
từ nhiều luồng. Vì vậy "các tab chạy ẩn đa luồng" được làm thành:

> **N luồng = N tiến trình Chrome headless**, mỗi cái một thư mục hồ sơ riêng
> `%LOCALAPPDATA%\VbdlisAuto\profiles\w1 … wN`, một phiên đăng nhập riêng.

```csharp
var o = new ChromeOptions();
o.AddArgument("--headless=new");             // tắt được để xem (chế độ "Hiện trình duyệt")
o.AddArgument("--window-size=1366,768");      // Kendo cần đủ rộng mới hiện đủ cột
o.AddArgument($"--user-data-dir={profileDir}");
o.AddUserProfilePreference("download.default_directory", downloadDir);
```

Trước khi bật Chrome cho một worker, `DriverFactory` xóa `SingletonLock` / `SingletonCookie` còn sót trong thư mục hồ sơ
(Chrome để lại khi bị tắt đột ngột) và thêm `--no-first-run`; sau khi mở, kiểm trang đầu tiên phải là VBDLIS chứ không
phải trang khôi phục của Chrome. Một thư mục hồ sơ chỉ được **một** Chrome dùng tại một thời điểm — không dùng hồ sơ
Chrome cá nhân của người dùng (đang mở sẽ bị khóa).

**Một worker = đúng một tab.** Trên VBDLIS thật, 2 tab chung một phiên bị lỗi văng (§2). Worker không bao giờ gọi
`SwitchTo().NewWindow()`; nếu trang tự mở cửa sổ/tab mới (ví dụ xem file), worker đọc xong thì đóng ngay và quay về
tab chính trước khi làm tiếp. Thấy hơn 1 tab đang mở ở bước kiểm tra đầu mỗi TB → đóng tab thừa, ghi cảnh báo.

**Chia việc:** `JobQueue` trong bộ nhớ app (thay cho lease của tiện ích):

- Mỗi TB chỉ được **một** worker nhận (`ConcurrentDictionary<soTB, workerId>`).
- Worker báo "còn sống" mỗi 20 giây; worker treo quá 3 phút → app hủy Chrome của nó; TB đang làm xử lý theo bảng
  "Worker chết / app tắt giữa chừng" ở §8.3 (chưa bấm nút ⚠ → trả về hàng chờ; đã bấm → khóa `M-…`).
- TB cùng chung thửa (D07 đã chặn ở kiểm tra) không bao giờ chạy song song.

**Số luồng** (VBDLIS hiện **cho nhiều phiên / tài khoản** — xem §2):

| VBDLIS cho phép | Cấu hình đề xuất |
|---|---|
| **Nhiều phiên / tài khoản** ← *hiện tại* | **1 tài khoản, nhiều luồng.** Bắt đầu **2 luồng**, theo dõi vài ngày rồi mới tăng; trần mặc định 4 |
| Chỉ 1 phiên / tài khoản (nếu sau này VBDLIS đổi) | 1 tài khoản = **1 luồng**; song song cần nhiều tài khoản Chuyên viên |
| Cho đăng nhập lần 2 nhưng **đá phiên 1** ra | Như trên: 1 tài khoản = **1 luồng** |

App vẫn giữ phòng vệ cho trường hợp VBDLIS đổi chính sách: nếu ≥ 2 luồng **cùng lúc** gặp `S-DANGXUAT` ngay sau khi một
luồng khác vừa đăng nhập → app tự hạ về 1 luồng và báo người dùng.

Mỗi Chrome headless tốn ~300–500 MB RAM; giới hạn số luồng theo RAM máy.

**Chế độ nhẹ** (bản Python, Cài đặt → Tăng tốc trang VBDLIS) giúp trang tải nhanh hơn:
- Không tải ảnh/font theo mẫu (`Network.setBlockedURLs`).
- Ẩn (không xóa) các khối nặng bằng CSS.
- Selenium không chờ trang tải hết (`eager`).

Không bao giờ chặn `.js` / `.css` / API của VBDLIS: Kendo/Angular cần đủ các file đó mới dựng được form.

---

## 8. Chính sách lỗi — bỏ hồ sơ, làm hồ sơ khác

### 8.1 Nguyên tắc

1. Gặp lỗi ở TB nào → **ghi lỗi + chụp màn hình** → **dọn trình duyệt** (đóng hộp thoại, về Danh sách) →
   **lấy TB kế tiếp**. Không dừng cả lô, không chờ người dùng.
2. **Không thử lại mù.** Chỉ thử lại **1 lần** với lỗi kỹ thuật xảy ra **trước** mọi nút ⚠.
3. Một TB lỗi **không bao giờ** làm TB khác bị đánh dấu lỗi.
4. **Cầu dao an toàn:** 5 TB liên tiếp (trên cùng worker) lỗi cùng một mã → worker tự dừng và báo
   (thường là trang đổi giao diện hoặc mất đăng nhập — chạy tiếp chỉ sinh thêm lỗi).

### 8.2 Mã lỗi

| Nhóm | Mã ví dụ | Khi nào | Xử lý |
|---|---|---|---|
| *(Dữ liệu)* | mã §5 giữ nguyên: `F01`, `T05`, `C08`, `D03`, `P02`… (không có dấu `-`) | Kiểm tra trước khi chạy | Không mở trình duyệt |
| **W** – Trang báo | `W-SBN-DUNG`, `W-THUA-TONTAI`, `W-MADON`, `W-DOICHIEU`, `W-PHAPLY`, `W-KYSO`, `W-CHONNGUOI`, `W-HOPLA` (hộp thoại lạ) | VBDLIS hiện hộp/toast lỗi hoặc trang không khớp dữ liệu | Ghi nội dung hộp (bỏ tên/CCCD), bỏ TB |
| **K** – Kỹ thuật | `K-TIMEOUT`, `K-KHONGTHAY` (không thấy nút/ô), `K-CRASH` | Selenium không tìm thấy / Chrome chết | Thử lại 1 lần nếu chưa qua nút ⚠, rồi bỏ TB |
| **S** – Phiên | `S-DANGXUAT` | Bị đưa về trang đăng nhập | Dừng worker đó, báo đăng nhập lại; TB đang làm → xem 8.3 |
| **M** – Kiểm tay | `M-LUUHOSO`, `M-THUCTHI`, `M-KETISO`, `M-TRAHOSO` | Lỗi xảy ra **sau** khi đã bấm nút ⚠ mà chưa thấy xác nhận | **Không bao giờ làm lại**, ghi `⚠ Cần kiểm tra tay` |

### 8.3 Nút không đảo ngược (⚠)

**Thực thi** (chuyển bước), **Trả hồ sơ**, **Kết ISO**, **Lưu hồ sơ** đều thay đổi dữ liệu trên máy chủ. Với mỗi nút
này, StateStore ghi 2 mốc:

| Mốc | Ghi khi | Ý nghĩa nếu app/worker chết ngay sau đó |
|---|---|---|
| `bam:<nút>` | Ngay **sau** khi lệnh click đã gửi đi | Không biết máy chủ đã nhận chưa → **khóa** `M-…` |
| `xacnhan:<nút>` | Thấy dấu hiệu thành công (toast, hộp đóng, trang về danh sách) | Bước đã xong, làm tiếp được |

Có `bam` mà không có `xacnhan` trong thời gian chờ → TB ghi `M-…` (`M-THUCTHI`, `M-TRAHOSO`, `M-LUUHOSO`, `M-KETISO`)
và **khóa**, kể cả khi mở app lần sau, cho tới khi người dùng xem trên VBDLIS rồi chọn
"Đã kiểm — đánh dấu xong bước này" (hồ sơ đã sang bước sau) hoặc "Cho chạy lại từ bước …" (hồ sơ chưa đổi).

**Worker chết / app tắt giữa chừng — TB đang làm xử lý thế nào:**

| Mốc cuối cùng trong StateStore | Xử lý |
|---|---|
| Chưa có `bam:` nào của giai đoạn đang làm | Trả TB về hàng chờ, làm lại giai đoạn đó từ đầu (bước "Kiểm trước" sẽ phát hiện phần đã nhập trên trang) |
| Có `bam:<nút>` chưa có `xacnhan` | Khóa `M-…` như trên |
| Có `xacnhan:<nút>` cuối giai đoạn | Giai đoạn đã xong, TB sang giai đoạn kế tiếp |

Khi mở app, mọi TB còn ở trạng thái "đang chạy" trong StateStore được xét theo bảng này trước khi chạy.

**Chế độ Chạy thử:** làm tất cả các bước điền, đối chiếu, nhưng **dừng trước** mọi nút ⚠ và ghi
`Chạy thử – dừng trước <nút>`. Bắt buộc dùng cho lần chạy đầu tiên trên mỗi máy.

---

## 9. File kết quả và cột Lỗi

Tên file: `<tên file gốc>_ketqua_<yyyyMMdd_HHmmss>.xlsx`, đặt cạnh file gốc. Là **bản sao** file gốc, thêm các cột
ở bên phải:

| Cột thêm | Nội dung | Ví dụ |
|---|---|---|
| **Trạng thái** | `✓ Xong` · `◐ Đã chuyển LĐ` · `○ Đã tiếp nhận` · `Chờ LĐ` · `Chờ Kết ISO tay` · `✗ Dữ liệu` · `✗ Lỗi` · `⚠ Cần kiểm tra tay` · `Chưa chạy` | `✗ Lỗi` |
| **Bước** | Giai đoạn và bước cuối làm tới | `B.6 Phiếu đối chiếu` |
| **Lỗi** | **Cột riêng cho lỗi**: `mã – lời nhắn`, nhiều lỗi thì mỗi lỗi một dòng trong ô | `W-DOICHIEU – Thửa 12.346: diện tích trang 802 ≠ dữ liệu 820`<br>`D03 – Thửa 2: diện tích "1.225" không rõ hàng nghìn hay thập phân` |
| **Cảnh báo** | Các mục 🔧/⚠ của bước kiểm tra | `C04 – Chủ 1: đã thêm số 0 đầu` |
| **Thời điểm** | Giờ kết thúc xử lý TB | `25/11/2026 09:14` |
| **Luồng** | Worker nào làm | `w2` |
| **Ảnh lỗi** | Đường dẫn ảnh chụp (link mở được) | `anh-loi\9103_091402.png` |

Ghi chú về trạng thái:

- `đang chạy` chỉ hiện trên lưới của app khi đang làm, **không** ghi vào file kết quả.
- `Chờ LĐ` và `Chờ Kết ISO tay` chỉ là nhãn trong file kết quả của lần xuất đó; trong StateStore TB vẫn là ◐ và lần
  chạy giai đoạn C sau sẽ tìm lại.

Tô màu cả dòng: xanh = ✓, vàng = ◐/○/chờ, đỏ = ✗, cam = ⚠. Có thêm sheet **Tổng hợp** (đếm theo trạng thái
và theo mã lỗi). Lời nhắn lỗi **không** chép họ tên/số giấy tờ từ trang — chỉ ghi mã, bước, số thửa.

Ngoài file kết quả: `logs\<ngày>.log` (Serilog) và `anh-loi\` — đều nằm trong thư mục dữ liệu, **không lên git**.

---

## 10. Đăng nhập và bảo mật

**Cách đề xuất (không lưu mật khẩu).** Đăng nhập VBDLIS cần mã **Google Authenticator**, nên chỉ đăng nhập tay được.
Bản thử Python ([app_python/](app_python/README.md)) đã làm theo cách này:

1. Lần đầu (hoặc khi phiên hết hạn), app mở **Chrome thường** cho từng worker.
   - Lệnh mở: `chrome.exe --user-data-dir=<profiles\wN> --remote-debugging-port=9221+N <trang VBDLIS>`.
   - Không có cờ tự động hóa, nên trang đăng nhập và Google không thấy "Chrome đang bị điều khiển".
2. Người dùng **tự gõ mật khẩu và mã OTP** trong cửa sổ đó. Cookie nằm trong thư mục hồ sơ của worker.
3. App gắn Selenium vào sau, bằng `debuggerAddress=127.0.0.1:9221+N`.
   - Đã đăng nhập khi: thấy đúng 1 tên `bgi.*` ở đầu trang, không còn ô mật khẩu, và URL nằm trong VBDLIS.
   - Nếu có cài tài khoản chuyên viên mà tên đọc được khác → `W-TAIKHOAN`.
4. Dùng lại phiên cho tới khi hết hạn (`S-DANGXUAT`).
   - Khi tách Selenium, app chỉ dừng chromedriver (`service.stop()`), **không** gọi `quit()`, nên Chrome và phiên vẫn còn.
   - "Chạy ẩn" là đưa cửa sổ ra ngoài màn hình (-32000, -32000), không dùng `--headless`.
5. Trạng thái nhanh của từng luồng đọc qua `http://127.0.0.1:<cổng>/json/list`, không cần chromedriver.
   - Thấy từ 2 tab VBDLIS trở lên trong một hồ sơ → báo đỏ (§2).
6. Lần đầu dùng Selenium, app **hỏi trước** khi để Selenium Manager tải chromedriver. Cũng có thể tự chỉ đường dẫn chromedriver.

Cách phụ (tùy chọn, tắt sẵn): lưu mật khẩu bằng **DPAPI / Windows Credential Manager** (mã hóa theo tài khoản Windows),
không bao giờ ghi ra file thường, log hay file kết quả. Lưu ý: bản mã DPAPI **không mang sang máy khác hoặc tài khoản
Windows khác** được — cài lại Windows hay đổi máy thì phải nhập lại mật khẩu.

Khác:

- Tên tài khoản Chuyên viên/Lãnh đạo nhận bước tiếp theo đặt trong `appsettings.json` (như `ctCV`, `ctLD` của tiện ích).
- File dữ liệu, StateStore, log, ảnh lỗi, thư mục hồ sơ Chrome nằm ngoài thư mục mã nguồn; `.gitignore` chặn
  `*.xlsx`, `*.csv`, `*.db`, `logs/`, `anh-loi/`, `profiles/`.
- Trước khi dùng thật: hỏi đơn vị quản lý VBDLIS xem có cho phép truy cập tự động / nhiều phiên không.

---

## 11. Giao diện WinForms

```
┌ VBDLIS Tự Động ─────────────────────────────────────────────────────────────┐
│ File: [D:\…\du-lieu.xlsx          ] [Chọn…] [Kiểm tra]   ⛔ 0  🔧 2  ⚠ 1     │
│ Giai đoạn: [x] A Tiếp nhận [x] B Nhập đơn [ ] C Hoàn tất   [ ] Tự Kết ISO   │
│ Luồng: [2 ▾]  [x] Chạy ẩn   [x] Chạy thử      [▶ Chạy] [■ Dừng] [Xuất file]│
├─────────────────────────────────────────────────────────────────────────────┤
│ TB   │ Số biên nhận           │ Trạng thái │ Bước          │ Luồng │ Lỗi     │
│ 9101 │ KH 2959.07777.12.345   │ ✓ Xong     │ C.6           │ w1    │         │
│ 9102 │ KH 2959.07777.12.347   │ ◐          │ B.8           │ w2    │         │
│ 9103 │ KH 2959.07777.13.12    │ ✗ Lỗi      │ B.6           │ w2    │ W-DOI…  │
│ 9104 │ KH 2959.07777.13.20    │ đang chạy  │ A.3           │ w1    │         │
├─────────────────────────────────────────────────────────────────────────────┤
│ w1: ● đang chạy TB 9104   w2: ● rảnh       Xong 1 · Lỗi 1 · Còn 2  [Nhật ký]│
└─────────────────────────────────────────────────────────────────────────────┘
```

- Tab **Kiểm tra dữ liệu**: bảng lỗi §5, bấm dòng → hiện TB/ô sai.
- Nút **Dừng**: worker làm xong bước an toàn hiện tại rồi dừng (không cắt ngang giữa nút ⚠ và xác nhận).
- Dòng `⚠ Cần kiểm tra tay`: chuột phải → "Đã kiểm — đánh dấu xong" / "Cho chạy lại từ bước …".

> **Bản thử Python + tkinter** ([app_python/README.md](app_python/README.md)) dùng bố cục khác, theo phác thảo của người dùng (26/11/2026):
> - **Trên:** các tab Tổng quan / Biên nhận / Chủ sử dụng / Thửa đất / Giấy tờ / Cài đặt. Mỗi tab gồm 4 ô nhỏ, 1 bảng lớn, 3 ô nhỏ, 1 bảng lớn.
> - **Phải:** Phiên đăng nhập, Dữ liệu, Chạy, Điều khiển, Xuất kết quả.
> - **Dưới:** bảng dữ liệu Excel cập nhật realtime, rồi tới Thông báo lỗi và Nhật ký.

---

## 12. Công nghệ và cấu trúc solution

| Thành phần | Chọn | Lý do |
|---|---|---|
| Nền tảng | .NET 8, WinForms | Có sẵn trên Windows, dễ phát hành 1 thư mục |
| Trình duyệt | `Selenium.WebDriver` 4.x + `Selenium.Support` | Selenium Manager tự tải đúng ChromeDriver |
| Đọc/ghi Excel | **ClosedXML** (MIT) | Không dùng EPPlus 5+ (cần giấy phép thương mại) |
| CSV | CsvHelper | Đọc CSV UTF-8 chuẩn |
| Trạng thái | Microsoft.Data.Sqlite | Nhớ tiến độ qua nhiều ngày. Bật `PRAGMA journal_mode=WAL`; **chỉ một luồng ghi** (worker gửi sự kiện vào `Channel`, một luồng ghi tuần tự) để tránh "database is locked" |
| Log | Serilog (+ File sink) | |
| Mật khẩu (tùy chọn) | DPAPI `ProtectedData` | |
| Test | xUnit + trang giả lập | Port `test/mock-vbdlis.html` của tiện ích để test Selenium không cần VBDLIS thật |

```
10_VBDLIS_WINFORM_SELENIUM/
├── README.md                     ← tài liệu này
├── VbdlisAuto.sln
├── src/VbdlisAuto/
│   ├── Program.cs
│   ├── appsettings.json          # tài khoản nhận bước, số luồng, thời gian chờ, ngoại lệ CCCD
│   ├── UI/        MainForm, ValidationView, SettingsForm, LogView
│   ├── Data/      HoSo (model), ExcelReader, CsvReader, Validator, ResultExporter
│   ├── Rules/     MdsdRules (ONT→ODT, thời hạn, nguồn gốc), CccdRules, AreaParser, BienNhanRules
│   ├── Engine/    JobQueue, WorkerPool, Worker, StateStore, ErrorCodes, CircuitBreaker
│   ├── Web/       DriverFactory, VbdlisSession (đăng nhập/phiên), Pages/ (TiepNhanPage,
│   │              NhapDonPage, QuyTrinhDialog, ChonNguoiDialog, LuuKhoPage, DanhSachPage),
│   │              FieldSetter (JS điền ô), DialogWatcher, Screenshots
│   └── Steps/     GiaiDoanA, GiaiDoanB, GiaiDoanC   # mỗi bước = 1 hàm có kiểm-trước / kiểm-sau
└── tests/
    ├── VbdlisAuto.Tests/         # Validator, Rules, ExcelReader, ResultExporter (không cần trình duyệt)
    └── mock/                     # trang giả lập VBDLIS cho test Selenium
```

**Mỗi bước** được viết theo khuôn `Kiểm trước → Làm → Kiểm sau`, trả về `Ok` hoặc `Lỗi(mã, lời nhắn)`;
bước có nút ⚠ đánh dấu StateStore trước khi bấm. Bộ chọn (selector) gom vào một chỗ (`Web/Pages`) để khi VBDLIS
đổi giao diện chỉ sửa một nơi.

---

## 13. Các điểm dễ gãy trên trang VBDLIS

Rút từ kinh nghiệm của tiện ích (README/HUONG-DAN bản 0.9 → 1.22):

| # | Điểm | Cách app xử lý |
|---|---|---|
| 1 | Dòng được chọn ở cửa sổ Chọn người (lớp `selectUser` / nền xanh / ✓ cột STT) | Dùng cả 3 dấu hiệu; không chắc chắn đúng 1 dòng → `W-CHONNGUOI`, không Thực thi |
| 2 | Trang tải lại sau Lưu hồ sơ / Thực thi | Sau nút ⚠ luôn chờ trang ổn định rồi xác định lại đang ở đâu |
| 3 | Hộp jconfirm thay cho toast | Đọc nội dung hộp, chỉ bấm theo mẫu đã biết; hộp lạ → `W-HOPLA` |
| 4 | Toast nhiễu "Bạn đã nhận được 1 yêu cầu xử lý hồ sơ…" | Lọc bỏ, không coi là kết quả thao tác |
| 5 | Ô có mặt nạ | Gán qua API thư viện (§6.4), đọc lại để xác nhận |
| 6 | Cửa sổ Quy trình bị cửa sổ Nhập đơn che | Xác định cửa sổ trên cùng bằng `elementFromPoint` |
| 7 | `a.btnXuLyTacVu[data-actioncode]` | Tìm tác vụ theo tên hiển thị + actioncode |
| 8 | Tìm danh sách theo "chứa chữ" | Luôn đọc lại khung Thông tin hồ sơ, phải trùng SBN tuyệt đối |
| 9 | "Đang xử lý..." khi Trả hồ sơ tới 5 phút | Chờ tối đa 5 phút, quá → `M-TRAHOSO` |
| 10 | Đường dẫn file > 260 ký tự | Chặn ở kiểm tra P03 |
| 11 | Phiên hết hạn giữa chừng | Nhận URL/ô đăng nhập → `S-DANGXUAT` |
| 12 | Headless khác giao diện thường | Cố định cỡ cửa sổ; luôn có chế độ "Hiện trình duyệt" để dò lỗi |

---

## 14. Lộ trình làm (MVP)

| Mốc | Nội dung | Cần VBDLIS thật? |
|---|---|---|
| **M0** | ExcelReader + Validator + ResultExporter + giao diện chọn file/bảng lỗi. Test bằng file giả TB 9101–9104. **Đã có bản thử Python/tkinter** (`app_python/`): kiểm tra dữ liệu, đăng nhập tay từng luồng, chạy nhiều luồng ở chế độ Mô phỏng, 22 unittest | Không |
| **M1** | Trang giả lập + DriverFactory + FieldSetter + DialogWatcher; chạy giai đoạn A trên trang giả lập | Không |
| **M2** | ~~Thử đa phiên~~ — **đã biết: 1 tài khoản chạy nhiều hồ sơ Chrome được** (26/11/2026). Còn lại: chạy 2 luồng Selenium trên vài TB thật, Chạy thử, xem có đụng nhau không | Có |
| **M3** | Giai đoạn A + B, **1 luồng, hiện trình duyệt, Chạy thử** → rồi chạy thật vài TB | Có |
| **M4** | Giai đoạn C (5 tác vụ, upload hồ sơ quét, Trả hồ sơ) | Có |
| **M5** | Chạy ẩn + nhiều luồng theo kết quả M2; cầu dao an toàn; StateStore qua nhiều ngày | Có |
| **M6** | (tùy chọn) vai trò Lãnh đạo — 1 luồng, tài khoản riêng | Có |

---

## 15. Câu hỏi còn mở

1. ~~VBDLIS có cho cùng tài khoản đăng nhập nhiều nơi không?~~ → **Có** (người dùng xác nhận 26/11/2026: 1 tài khoản
   Chuyên viên đang chạy nhiều đơn ở nhiều hồ sơ Chrome). Mở lại câu hỏi nếu thấy bị đăng xuất bất thường.
2. Có được dùng **nhiều tài khoản Chuyên viên** cho một máy không?
3. Đơn vị quản lý hệ thống có cho phép **truy cập tự động** không?
4. ~~Trang đăng nhập có **captcha / OTP** không?~~ → **Có OTP Google Authenticator** (người dùng, 26/11/2026). Vì vậy chỉ đăng nhập tay theo §10; mỗi luồng đăng nhập một lần.
5. ~~Chế độ kiểm tra: nghiêm ngặt cả file hay chỉ chạy TB đạt chuẩn?~~ → **Luôn bỏ TB lỗi, chạy phần còn lại**
   (người dùng, 27/11/2026: «trường hợp dữ liệu lỗi phải bỏ luôn… tool chỉ up dữ liệu lên»).
6. Có cần đọc CSV dạng cũ của tiện ích (mỗi dòng một người/một thửa) không, hay chỉ .xlsx 1 TB = 1 dòng?
7. Giai đoạn C có tự chạy định kỳ (vd mỗi 30 phút quét TB ◐ xem Lãnh đạo trả về chưa) hay người dùng tự bấm?
