---
name: vbdlis-nhap-don-chu-thua
description: Phương án xử lý phần Chủ sử dụng (nhiều chủ / chung quyền – người dùng chung, vợ chồng) và Thửa đất ở bước "Nhập đơn đăng ký" trên VBDLIS (bgi.mplis.gov.vn), lấy từ tiện ích VBDLIS Điền Nhanh (repo HOANGGLEEE/ThucTap). Dùng khi cần nhập/điền/kiểm tra chủ sử dụng và thửa đất trong cửa sổ Nhập đơn đăng ký, chỉnh tiện ích, viết lại logic "Thêm → Cá nhân" / "Thêm → Thửa đất", nhận đúng hồ sơ của TB nào, đối chiếu số liệu đơn với dữ liệu TBXN, hoặc xử lý TB có nhiều chủ, trùng thửa, thiếu diện tích / mục đích.
---

# VBDLIS – Nhập đơn đăng ký: Chủ sử dụng (chung quyền) và Thửa đất

Nguồn: tiện ích Chrome **VBDLIS Điền Nhanh** v1.11.2 (`vbdlis-dien-nhanh/panel.js`, `filler.js`, `page-setter.js`) trong repo `HOANGGLEEE/ThucTap`. Mã nguồn các hàm then chốt nằm nguyên văn ở [references/ma-nguon.md](references/ma-nguon.md) – đọc khi cần chi tiết hoặc khi sửa tiện ích.

Trả lời bằng **tiếng Việt**, ngắn gọn, ghi rõ số TB, chủ thứ mấy, thửa `<số thửa>/<số tờ>`.

> "Chung quyền" ở đây = TB có **nhiều người cùng đứng tên** (người dùng chung, vợ/chồng, đồng sử dụng). VBDLIS không có trang riêng: mỗi người là **một lần Thêm → Cá nhân** trong cùng đơn, cùng nằm trong cây `#treeChuSuDung`.

---

## 1. Quy tắc bắt buộc (người dùng đã chốt)

1. **Không bấm nút Lưu nào**: Lưu, Lưu thông tin đăng ký, Hoàn tất, Thực thi. **Không trả lời hộp hỏi** của trang ("Giấy tờ tùy thân đã tồn tại…", "Cập nhật địa chỉ tài sản"). Chỉ được: mở cửa sổ nhập (Thêm → Cá nhân / Thửa đất), điền, tô vàng nút, đặt con trỏ vào nút Lưu để người dùng nhấn Enter.
2. TB có nhiều chủ → **thêm TẤT CẢ** chủ, lần lượt từng người (kể cả người dùng chung có cờ `tuyChon`).
3. Chủ: chỉ điền **Năm sinh**. **Không** điền Ngày sinh, Ngày cấp, Ngày hết hạn.
4. **Tên theo thẻ CCCD / Căn cước**; thẻ mờ / không có thẻ mới theo TBXN; khác nhau thì ghi `ghiChu`.
5. Thửa: **Thời hạn SD = "50 năm"**, **Nguồn gốc = "Công nhận QSDĐ như giao đất không thu tiền sử dụng đất"**.
6. Diện tích dùng dấu chấm thập phân: `56,5` → `56.5`; `1.712,6` → `1712.6`. Mơ hồ (`1.225`, `1,225`) → **báo lỗi, không đoán**.
7. Mọi ô địa chỉ lấy theo **mục 1c của TBXN**. Thửa không có địa chỉ riêng → dùng địa chỉ người nộp.
8. Đơn: **Điều kiện cấp giấy = "Chưa đủ điều kiện cấp giấy"**, tích **Đăng ký lần đầu**.
9. Bước tiếp nhận chỉ thêm thửa đầu; **các thửa còn lại thêm ở bước Nhập đơn đăng ký** (bước này thêm đủ mọi thửa).
10. Dữ liệu cá nhân không đưa lên git.

---

## 2. Trình tự xử lý ("▶ Chạy cả TB" khi đang mở cửa sổ Nhập đơn đăng ký)

Điều kiện vào: cửa sổ trên cùng có tiêu đề khớp `/^nhap don dang ky\b/` (sau khi bỏ dấu, chữ thường). Đang mở cửa sổ Cá nhân / Thông tin thửa đất → dừng, bảo người dùng Lưu hoặc Đóng trước. Đang ở "Quy trình xử lý" → bảo bấm "Xử lý tác vụ".

### Bước 0 – Nhận hồ sơ đang mở là của TB nào (`identifyDon` + `matchTb`)
- Đọc cây `#treeChuSuDung` và `#treeTaiSan` (đọc lại tối đa ~5 giây nếu jstree còn `.jstree-loading`).
- Chấm điểm mỗi TB: `điểm = 2×thửa trùng + chủ trùng − 2×thửa lạ − chủ lạ`.
- **Đơn có thửa thì TB phải trùng ít nhất 1 thửa** (một người có thể đứng tên nhiều TB, trùng chủ chưa đủ).
- 1 TB khớp nhất: đúng TB đang chọn → làm tiếp; TB khác → **tự chọn TB đó** và báo.
- Nhiều TB khớp như nhau, hoặc cây trống/đang tải → **dừng, hiện nút "Đúng là hồ sơ của TB … – làm tiếp"** (token dùng 1 lần).
- Không khớp TB nào → dừng.
- Khớp được → TB chưa có tiến độ thì đánh dấu "đã tiếp nhận".

### Bước 0b – Chốt (`gateTb`)
- TB **⏸ Tạm hoãn** → dừng, nút "Bỏ tạm hoãn, chạy TB …".
- Có `ghiChu`, thửa thiếu dữ liệu, trùng thửa với TB khác → **không dừng**, chỉ in 1 dòng "⚠ Ghi chú: …" rồi chạy tiếp.

### Bước 1 – Kiểm dữ liệu
- Lỗi chặn: không có chủ; chủ thiếu họ tên; không có thửa.
- Thửa thiếu số thửa hoặc số tờ → **bỏ qua thửa đó** (báo người dùng tự thêm).
- Thửa thiếu diện tích / mục đích / địa chỉ → vẫn mở cửa sổ, nhắc **điền tay**, không đặt con trỏ vào Lưu.
- Trang đang hiện hộp hỏi → dừng, bảo trả lời trước.

### Bước 2 – Điều kiện cấp giấy + Đăng ký lần đầu (section `donDK`)
Chọn "Chưa đủ điều kiện cấp giấy", tích "Đăng ký lần đầu". Có thay đổi thì chờ 800 ms (trang tự sinh Mã đơn). Giá trị `(không đổi)` → không đụng vào ô.

### Bước 3 – Từng CHỦ, rồi từng THỬA (vòng lặp chung)
Cho mỗi mục:
1. Chờ hộp hỏi của trang đóng (người dùng tự trả lời).
2. Cửa sổ trên cùng phải là "Nhập đơn đăng ký".
3. **Đã có trong đơn** (`donHas`) → đánh dấu xong, bỏ qua (chạy lại không thêm trùng).
4. Dấu `pending` còn từ lần trước mà đơn vẫn chưa có → **dừng hỏi lại** (người dùng đã bấm Đóng? hay Lưu mà không hiện?). Chạy lần nữa mới mở lại.
5. Bấm nút **Thêm** (id `btnThemChuSuDung` / `btnThemTaiSan`; không có id thì tìm theo `title` "Thêm chủ sử dụng" / "Thêm tài sản") → chọn mục **"Cá nhân"** / **"Thửa đất"** trong dropdown (phải duy nhất). Chặn `href` để không chuyển trang. Chờ cửa sổ mới tối đa 15 s (+30 s nếu chậm, **không bấm Thêm lần 2**).
6. Điền các ô (mục 3, 4). Đặt dấu `pending`.
7. Mọi ô ✓ và dữ liệu đủ → **focus nút "Lưu"** của cửa sổ (viền vàng), hiện dòng tóm tắt, người dùng nhấn Enter. Ngược lại chỉ nhắc tự bấm Lưu.
8. Kêu "ting" + nháy tên tab; chờ (tối đa 20 phút) tới khi cửa sổ trên cùng quay về "Nhập đơn đăng ký" và không còn hộp hỏi.
9. Kiểm lại trong cây (8 giây): có → xong; không có → dừng ("bấm Đóng?").

### Bước 4 – Đối chiếu có mặt
Mọi chủ, mọi thửa (trừ thửa thiếu số) phải có trong cây đơn; thiếu → dừng, liệt kê.

### Bước 5 – Phiếu đối chiếu số liệu (`buildSheet`) – xem mục 5
Có ô ✗ → **dừng, không tô nút**; người dùng sửa (chọn mục → Sửa) rồi chạy lại.

### Bước 6 – Tô vàng "Lưu thông tin đăng ký"
Không bấm. Người dùng tự bấm rồi **Hoàn tất** (1 lần). Toast "Lưu đơn đăng ký thành công" → đánh dấu TB **✓ Xong** (chỉ khi cây đơn đúng TB; không chắc thì hiện nút "Đánh dấu…").

---

## 3. Chủ sử dụng – cửa sổ "Thông tin cá nhân"

Tiêu đề hợp lệ: `/^((thong tin|them|moi|cap nhat|sua|chi tiet) )*(ca nhan|chu su dung|nguoi su dung|chu so huu)\b/`.

| Ô (nhãn trên trang) | Kiểu | Giá trị |
|---|---|---|
| Loại đối tượng | select, khớp đúng, không bắt buộc | `loaiDoiTuong` hoặc "Cá nhân trong nước" |
| Dân tộc | select, khớp đúng, không bắt buộc | `danToc` hoặc "Kinh" |
| Quốc tịch 1 / Quốc tịch | select, khớp đúng, không bắt buộc | `quocTich` hoặc "Việt Nam" |
| Loại giấy tờ | select, khớp đúng | `loaiGiayTo` hoặc "Căn cước công dân" (thẻ mẫu mới → "Căn cước") |
| Họ tên chủ / Họ tên / Họ và tên | text | `hoTen` (theo thẻ CCCD) |
| Năm sinh | text, ép ghi | `namSinh`, hoặc 4 số cuối `ngaySinh` |
| Giới tính | checkbox cạnh chữ "Nam" | tích nếu Nam, bỏ tích nếu Nữ; không rõ → không đụng |
| Số giấy tờ | text | `soGiayTo` |
| Nơi cấp | select/text, khớp đúng | `noiCap` |
| Địa chỉ chi tiết / Địa chỉ | text | `diaChi` (mục 1c TBXN) |
| Ngày sinh, Ngày cấp, Ngày hết hạn | — | **KHÔNG điền** |

**Nhận chủ đã có trong đơn** (chống thêm trùng):
- Số giấy tờ ≥ 9 chữ số → tìm đúng dãy số đó trong text cây `#treeChuSuDung`.
- Không có số → so họ tên (bỏ dấu) + "nam sinh <năm>".

**Nút cây chủ**: `Bà: <Họ tên> - Năm sinh:1957 - Địa chỉ: … - Số CCCD:027…`. "Ông/Bà:" = **chưa chọn giới tính** (coi là lệch). Nút nhóm "Cá nhân -1790…_" bỏ qua.

Trang hỏi "Giấy tờ tùy thân đã tồn tại…" → **người dùng tự trả lời**, tiện ích chờ.

**Kiểm CCCD**: 12 chữ số; chữ số thứ 4: 0 nam 19xx, 1 nữ 19xx, 2 nam 20xx, 3 nữ 20xx; chữ số 5–6 = hai số cuối năm sinh.

---

## 4. Thửa đất – cửa sổ "Thông tin thửa đất"

Tiêu đề hợp lệ: `/^((them|moi|thong tin|chi tiet|cap nhat|sua) )*thua dat\b/` (không dùng cho "Tìm thửa đất").

| Ô (nhãn trên trang) | Kiểu | Giá trị |
|---|---|---|
| MĐSD cấp giấy / Mục đích sử dụng | select, không bắt buộc | `mdsd` (vd LUC, ONT+CLN) – thiếu thì người dùng chọn tay |
| Số thửa / Số thứ tự thửa / Thửa đất số | text (ô số có mặt nạ) | `soThua` |
| Số tờ / Số hiệu tờ bản đồ / Tờ bản đồ (số) | text (ô số có mặt nạ) | `soTo` |
| Diện tích | text, **mọi ô cùng nhãn**, ô số định dạng | `normArea(dienTich)` |
| Diện tích PL / Diện tích pháp lý | text, không bắt buộc | `dienTichPL` hoặc bằng Diện tích |
| Nguồn gốc đất / Nguồn gốc sử dụng đất | select, khớp đúng | mặc định Công nhận QSDĐ như giao đất không thu tiền SDĐ |
| Thời hạn SD / Thời hạn sử dụng | bất kỳ, ép ghi, khớp đúng | `thoiHan` hoặc "50 năm" |
| Địa chỉ chi tiết / Địa chỉ | text | `diaChi` thửa, không có thì địa chỉ người nộp |

**Chuẩn hóa diện tích (`normArea`)**: bỏ khoảng trắng và đuôi m²/m2; `\d+(\.\d+)?` giữ nguyên; `56,5` → `56.5`; `1.712,6` → `1712.6`; `1.225` / `1,225` / chữ → lỗi. Giá trị lỗi được gửi kèm tiền tố `✗` để bộ điền chắc chắn từ chối và báo ✗.

**Nhận thửa đã có trong đơn**: tìm `<soThua> (<soTo>)` trong text `#treeTaiSan`, bỏ số 0 đầu (`05` = `5`). Khóa so: `soTo|soThua`.

**Nút cây thửa**: `22 (231) - Diện tích: 78.1 m² - Địa chỉ: …`; nút con mục đích `LUC: - Số thứ tự:1 - Diện tích:78.1 m² - Thời hạn: 50 năm`. Nút nhóm "Thửa đất lịch sử -…" bỏ qua.

---

## 5. Phiếu đối chiếu số liệu (đơn trên VBDLIS ↔ dữ liệu TB)

Ký hiệu: ✓ khớp · ✗ lệch · ⚠ dữ liệu thiếu (người dùng tự điền) · • trang không hiện để so.

**Chủ** (tìm nút theo số giấy tờ, không có thì họ tên + năm sinh):
- Họ tên: so bằng `toneFold` – giữ dấu thật nhưng không câu nệ chỗ đặt dấu thanh (Thủy = Thuỷ, Hòa = Hoà; Cừ ≠ Cử, Hà ≠ Hả).
- Năm sinh: trang có nhãn mà trống → ✗.
- Giới tính: "Ông/Bà" → ✗ (chưa chọn); Ông = Nam, Bà = Nữ.
- Số giấy tờ: so chữ số; nhãn có mà trống → ✗.

**Thửa**:
- Diện tích: lệch < 1e-6 là khớp (số trang kiểu `1,225 m²` hiểu dấu phẩy là hàng nghìn).
- Mục đích: dữ liệu `ONT+CLN` thì cả hai mã phải có.
- Thời hạn: chỉ so khi cả hai dạng "N năm" / "Lâu dài".

**Bắt thêm**: chủ / thửa bị thêm 2 lần vào đơn (✗); mục có trong đơn mà dữ liệu TB không có (⚠, nhắc chắc là cố ý).

---

## 6. Kỹ thuật trang VBDLIS cần nhớ

- Cửa sổ "Quy trình xử lý" (z-index 1050) **vẫn mở nằm dưới** "Nhập đơn đăng ký" (`#mdlRemoteForm`, z-index 1060). Cửa sổ trên cùng tìm bằng **hit-test `elementFromPoint`** tại nhiều điểm, bỏ qua bảng điền của tiện ích; không quyết được thì xếp theo z-index rồi thứ tự DOM.
- Tìm ô theo **nhãn hiển thị** (bỏ dấu, bỏ `* : ?`), không theo id; ưu tiên `<label>` (có `for=`).
- Ô có mặt nạ (`.number`, `.area`, `.datepicker`, inputmask, AutoNumeric, Kendo) phải điền **bằng thư viện của trang** trong MAIN world (`page-setter.js`): AutoNumeric `.set(num)` / `$(el).autoNumeric('set')` / `kendoNumericTextBox.value()`; có đường dự phòng khi không có jQuery. Điền một lần (tránh hiện "2" rồi mới "22").
- Hộp hỏi dạng jconfirm (`role=dialog`, chỉ có nút, không có ô nhập). Thông báo dạng toastr; bỏ qua toast nhiễu "Bạn đã nhận được 1 yêu cầu xử lý hồ sơ…".
- Id nút: `btnThemChuSuDung`, `btnThemTaiSan` (Thêm), `btnLuuDangKyThongTinDangK` (Lưu thông tin đăng ký / Hoàn tất – **không bấm**), `btnExecuteCommand` (Thực thi – **không bấm**).
- Toast thành công: "Cập nhật đơn đăng ký thành công" (sau Lưu thông tin đăng ký), "Lưu đơn đăng ký thành công" (sau Hoàn tất).

---

## 7. Bảng tình huống → xử lý

| Tình huống | Xử lý |
|---|---|
| TB nhiều chủ / người dùng chung / vợ chồng | Thêm lần lượt tất cả, mỗi người một lần Thêm → Cá nhân, chờ Lưu rồi mới sang người sau |
| Chủ / thửa đã có trong đơn | Bỏ qua, đánh dấu ✓ (không thêm trùng) |
| Người dùng bấm Đóng thay vì Lưu | Dừng; lần chạy sau hỏi lại một lần trước khi mở lại mục đó |
| Cửa sổ mở chậm | Chờ thêm 30 s, điền vào cửa sổ đó, không bấm Thêm lần 2 |
| Thửa thiếu số thửa/số tờ | Bỏ qua, báo người dùng tự thêm |
| Thửa thiếu diện tích/mục đích | Mở, điền phần có, nhắc điền tay, không focus Lưu |
| Diện tích mơ hồ (1.225) | Báo ✗, không đoán |
| Đơn khớp nhiều TB (cùng chủ, chưa có thửa) | Dừng, nút xác nhận TB |
| Đơn khớp rõ TB khác | Tự chọn TB đó, báo |
| TB tạm hoãn | Dừng, nút Bỏ tạm hoãn |
| TB trùng thửa với TB khác / có ghi chú | Chạy tiếp, in 1 dòng ⚠ |
| Phiếu đối chiếu có ✗ | Dừng, không tô nút; sửa trên VBDLIS rồi chạy lại |
| Trang hỏi "Giấy tờ tùy thân đã tồn tại…" | Người dùng tự trả lời; tiện ích chờ |

---

## 8. Mẫu dữ liệu một TB (giả)

```json
{
  "tb": "1817",
  "soBienNhan": "KH 2959.07777.270.90-270.119",
  "nguoiNop": { "hoTen": "NGUYỄN VĂN A", "soGiayTo": "024054000000", "diaChi": "Tổ dân phố X, phường Việt Yên, TP Bắc Ninh" },
  "chu": [
    { "hoTen": "NGUYỄN VĂN A", "namSinh": "1954", "gioiTinh": "Nam", "loaiGiayTo": "Căn cước công dân",
      "soGiayTo": "024054000000", "noiCap": "Cục Cảnh sát Quản lý hành chính về TTXH", "diaChi": "Tổ dân phố X, phường Việt Yên, TP Bắc Ninh" },
    { "hoTen": "TRẦN THỊ B", "namSinh": "1957", "gioiTinh": "Nữ", "soGiayTo": "024157000000",
      "noiCap": "Cục Cảnh sát Quản lý hành chính về TTXH", "diaChi": "Tổ dân phố X, phường Việt Yên, TP Bắc Ninh", "tuyChon": true }
  ],
  "thua": [
    { "soThua": "90", "soTo": "270", "dienTich": "1712.6", "mdsd": "LUC", "diaChi": "Tổ dân phố Y, phường Việt Yên, TP Bắc Ninh" },
    { "soThua": "119", "soTo": "270", "dienTich": "56.5", "mdsd": "ONT+CLN" }
  ],
  "ghiChu": ""
}
```
`tuyChon: true` = người dùng chung (chỉ để gắn nhãn; vẫn được thêm như mọi chủ). Các trường không có thì dùng mặc định ở mục 3, 4.
