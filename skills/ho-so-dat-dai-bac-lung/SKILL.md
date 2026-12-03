---
name: ho-so-dat-dai-bac-lung
description: Hồ sơ đăng ký đất đai xã Bắc Lũng. Trên VBDLIS có 2 tài khoản chuyên viên và 1 tài khoản lãnh đạo - Thảo làm bước 2 tác vụ, Bình làm bước 5 tác vụ và Kết ISO rồi gửi Thảo, Thảo làm bước cuối. Thư mục đẩy lên tách riêng TB cho từng thửa, tên file `TBT <tờ>_<thửa>.pdf`, kèm một file `DDK.pdf`. Khi Lưu kho hồ sơ quét, DDK và TB đặt tên theo số tờ, số thửa thay cho tên mặc định. Dùng khi người dùng nhắc tới xã Bắc Lũng, chuyên viên Thảo hoặc Bình, TB từng thửa, file TBT, khi cần chuẩn bị hoặc kiểm tra thư mục đẩy lên, ghép TB với đơn, kiểm tra sai sót bộ đơn Bắc Lũng, hoặc chỉnh công cụ VBDLIS cho Bắc Lũng. KHÔNG dùng cho phường Việt Yên; Việt Yên dùng skill ho-so-dat-dai-viet-yen.
---

# Hồ sơ đăng ký đất đai xã Bắc Lũng: phân vai tài khoản VBDLIS, TB từng thửa, thư mục đẩy lên (lập 01/12/2026)

File riêng cho **xã Bắc Lũng**, tách từ skill `ho-so-dat-dai-viet-yen` (bản tổng hợp đến 22/11/2026). Các nguyên tắc chung và cách đọc hồ sơ scan được giữ lại. Phần nghiệp vụ riêng của Bắc Lũng được thay:

- phân vai 3 tài khoản trên VBDLIS;
- mỗi thửa một TB riêng;
- cách đặt tên file trong thư mục đẩy lên và khi Lưu kho hồ sơ quét.

Chỗ ghi **⟨CHƯA CÓ⟩** là thông số Bắc Lũng chưa biết. Chỗ ghi **⟨CẦN XÁC NHẬN⟩** là cách hiểu tạm, chưa được người dùng chốt. Gặp các chỗ này thì **hỏi người dùng**. **Không lấy số, mã hay tên của Việt Yên để điền vào.**

- Trả lời người dùng bằng **tiếng Việt**, ngắn gọn, có số liệu. Mỗi vấn đề ghi kèm thư mục hoặc hồ sơ, họ tên, số tờ_thửa, tên file gốc và trang.
- **Chính xác quan trọng hơn tốc độ.** Không đoán số, không bịa thửa.
- Quy tắc ở mục 1–6 là bản mới nhất cho Bắc Lũng. Phần chép từ Việt Yên (Phụ lục A–D) chỉ áp dụng ở chỗ không trái mục 1–6.
- Bước xem bằng mắt (contact sheet, montage, ảnh soát) là bước quan trọng nhất để bắt lỗi OCR. Không bỏ qua.

---

## 0. Chọn việc

| Người dùng cần | Làm theo |
|---|---|
| Hỏi ai làm bước nào trên VBDLIS | Mục 3 |
| Chuẩn bị hoặc kiểm tra thư mục đẩy lên (`DDK.pdf` + các `TBT <tờ>_<thửa>.pdf`) | Mục 4 |
| Đặt tên DDK và TB khi Lưu kho hồ sơ quét (bước 5 tác vụ) | Mục 5 |
| Ghép TB (từng thửa) với đơn thành thư mục đẩy lên | Mục 6 |
| "Kiểm tra dữ liệu sai sót" một bộ đơn | Phụ lục B (K1–K8), bỏ phần quy đổi tờ của Việt Yên |
| Làm TB mới | Mục 7, chỉ làm khi đã đủ thông số ở mục 2 |
| Chỉnh app VBDLIS Auto cho Bắc Lũng | Mục 8 |

---

## 1. Nguyên tắc bắt buộc

Giữ nguyên các nguyên tắc của Việt Yên:

1. Đọc mọi thứ **3 lượt**: máy OCR, đọc bằng mắt, rồi đối chiếu chéo. Sau đó báo vấn đề để người dùng quyết; không tự quyết chỗ mập mờ.
2. **Không xoá, không bỏ hồ sơ nào khi người dùng chưa chỉ đạo.**
   - Bản scan trùng hoặc trang lạc: cho vào `_BAN_SCAN_TRUNG`.
   - Đơn chưa có TB: cho vào `_DON_CHUA_CO_TB`.
   - TB không có đơn: vẫn liệt kê và báo.
3. **Không sửa file gốc**, chỉ làm trên bản sao. Ghi kết quả vào thư mục mới, không ghi vào thư mục nguồn. File người dùng gửi lại thì so md5 và dùng bản mới nhất.
4. **CCCD là dữ liệu cá nhân**: chỉ dùng trong hồ sơ, không đưa ra ngoài. Tài khoản, mật khẩu và mã Google Authenticator của Thảo, Bình và lãnh đạo **không ghi vào file nào**.
5. **Số tờ/thửa trong tên file lấy theo TB** (văn bản đã ký), không theo số dân ghi trên đơn. Lệch thì báo.
6. Phiên mới thì kết quả cũ không còn trên máy. Phải tìm lại; không có thì làm lại từ nguồn và nói rõ.

---

## 2. Thông số xã Bắc Lũng (điền dần khi người dùng cung cấp)

| Thông số | Bắc Lũng | Việt Yên (chỉ để so, KHÔNG dùng) |
|---|---|---|
| Tên đơn vị trên văn bản | xã Bắc Lũng; tỉnh/TP ⟨CẦN XÁC NHẬN⟩ | phường Việt Yên, TP Bắc Ninh |
| Ô Phường/Xã khi tiếp nhận trên VBDLIS | `Xã Bắc Lũng (Huyện Lục Nam)` (đã chạy thật 01/12/2026) | `Phường Việt Yên (Phường Bích Động - Thị xã Việt Yên cũ)` |
| Quy trình VBDLIS | `XA_KH2959` (giống Việt Yên; đã chạy thật 01/12/2026) | `XA_KH2959` |
| Mẫu số biên nhận | 15 chữ số, **VBDLIS tự cấp khi bấm Lưu hồ sơ** ở bước tiếp nhận, ví dụ `7498120260xxxxx`. App ghi số này vào cột Số biên nhận của Excel; B và 5 tác vụ tìm hồ sơ theo số này | `KH 2959.07777.<tờ>.<thửa>[-<tờ>.<thửa>…]` |
| Tài khoản chuyên viên Thảo | `bgi.⟨CHƯA CÓ⟩` | 1 tài khoản chuyên viên làm hết |
| Tài khoản chuyên viên Bình | `bgi.⟨CHƯA CÓ⟩` | (không có) |
| Tài khoản lãnh đạo | `<tk-lanh-dao>` (tài khoản lãnh đạo xã, điền ở tab Cài đặt), chọn ở «3. Lãnh đạo UBND xã» (đã chạy thật 01/12/2026). Gõ sai 1 chữ là lỗi W-CHONNGUOI | tài khoản lãnh đạo UBND |
| Số tờ trong tên `TBT` là 2 cấp hay 3 cấp; có phải quy đổi không | ⟨CẦN XÁC NHẬN⟩. Thư mục mẫu có tờ 18, 56, 57, 63, 64, 65, 72 | Tĩnh Lai +155, Lý Nhân +230, Trung Xuân đã 2 cấp |
| Excel đối chiếu (tên file, sheet, cột) | ⟨CHƯA CÓ⟩ | `Tổng P Việt Yên giao xã KH…xlsx`, sheet "Giao xã" |
| Mẫu TB 1 thửa (.docx), người ký, địa danh ghi ngày | ⟨CHƯA CÓ⟩ | `KH 2959.07777....TBXN 1 THỬA.docx`, Phó Chủ tịch UBND phường |
| Cách ghi địa chỉ thửa | ⟨CHƯA CÓ⟩ | `Xứ đồng …, KDC …, Tổ dân phố …, phường Việt Yên, TP Bắc Ninh` |
| Đánh số TB khi mỗi thửa một TB | ⟨CẦN XÁC NHẬN⟩: mỗi thửa một số TB riêng, hay dùng chung số kèm đuôi | Mỗi hồ sơ (nhiều thửa) một số TB |
| Tên thư mục của mỗi hồ sơ trong thư mục đẩy lên | ⟨CẦN XÁC NHẬN⟩ | `TB <số>` |

---

## 3. Xử lý trên VBDLIS: phân vai 3 tài khoản

### 3.1 Nguyên văn người dùng (01/12/2026)

> tại đây xử lý bằng 2 tài khoản chuyên viên
> tài khoản chuyên viên Thảo làm bước 2 bước
> tài khoản chuyên viên Bình làm bước 5 bước
> tài khoản lãnh đạo duyệt iso
> thư mục đẩy lên thay vì 1 TB cho nhiều thửa, họ sẽ tách riêng TB cho từng thửa
> DDK và TB ở bước 5 bước sẽ đc đặt theo tên số tờ số thửa theo từng thay vì đặt theo tên mặc định
> Bình kết ISO gửi Thảo, Thảo làm nốt bước cuối lãnh đạo

Mọi cách hiểu ở mục 3–5 đều suy từ đoạn trên. Người dùng nói khác thì sửa mục 3–5 theo lời người dùng.

### 3.2 Các bước của hồ sơ trên VBDLIS

Lấy theo cách làm ở Việt Yên, ghi trong README của dự án VBDLIS Auto, mục 6:

1. **Tiếp nhận hồ sơ**, rồi chuyển tiếp sang **"2. Chuyên viên"**.
2. **"2. Chuyên viên"**: cửa sổ Quy trình có **2 tác vụ** là "Nhập đăng ký" và "Giấy tờ đính kèm". Đây là **"bước 2 bước"**. Xong thì chuyển tiếp **"3. Lãnh đạo UBND xã"**.
3. **Lãnh đạo** ký duyệt, rồi chuyển **bước 4** cho chuyên viên.
4. **Chuyên viên**: Quy trình **5 tác vụ**, trong đó có Cập nhật dữ liệu pháp lý, Lưu kho hồ sơ quét và Kết ISO. Đây là **"bước 5 bước"**. Xong thì chuyển **"5. Trả kết quả"**.
5. **Trả hồ sơ**.

Ở Việt Yên, một tài khoản chuyên viên làm hết bước 1, 2, 4, 5. Lãnh đạo chỉ ký ở bước 3.

### 3.3 Phân vai ở Bắc Lũng (cách hiểu hiện tại)

| Bước | Tài khoản | Việc | Chuyển cho |
|---|---|---|---|
| 1. Tiếp nhận hồ sơ | **Thảo** ⟨CẦN XÁC NHẬN: ai tiếp nhận⟩ | Tiếp nhận, thêm thửa đầu, Lưu hồ sơ | "2. Chuyên viên": chọn tài khoản **Thảo** |
| 2. Chuyên viên, 2 tác vụ | **Thảo** | Nhập đăng ký (mọi chủ, mọi thửa) và Giấy tờ đính kèm | "3. Lãnh đạo UBND xã": chọn tài khoản lãnh đạo |
| 3. Lãnh đạo | **Lãnh đạo** | Ký duyệt | Bước 4: chọn tài khoản **Bình**, không phải Thảo ⟨CẦN XÁC NHẬN⟩ |
| 4. Chuyên viên, 5 tác vụ | **Bình** | Cập nhật dữ liệu pháp lý; Lưu kho hồ sơ quét (DDK và từng TB, đặt tên theo tờ/thửa, mục 5); **Kết ISO** | Gửi **Thảo** qua bước "5. Trả kết quả" ⟨CẦN XÁC NHẬN: README dự án VBDLIS Auto mục 6.3 ghi bước này chỉ có Chuyển tiếp → Thực thi, không có cửa sổ Chọn người; chưa rõ Bình chọn Thảo bằng cách nào⟩ |
| Lãnh đạo duyệt ISO | **Lãnh đạo** | ⟨CẦN XÁC NHẬN: lãnh đạo có thêm một lần duyệt sau khi Bình Kết ISO không, hay "duyệt" chính là lần ký ở bước 3⟩ | |
| Bước cuối | **Thảo** | "Làm nốt bước cuối lãnh đạo" ⟨CẦN XÁC NHẬN: Thảo Trả hồ sơ, hay Thảo chuyển hồ sơ lên lãnh đạo ở bước cuối⟩ | |

Quy tắc khi làm:

- **Mỗi tài khoản chỉ làm bước của mình.** Thấy hồ sơ đang chờ người khác (ví dụ Thảo thấy hồ sơ đang ở bước của Bình) thì bỏ qua, không mở xử lý.
- **Khi có cửa sổ Chọn người, chọn đúng tài khoản nhận theo bảng trên, và chỉ đúng 1 dòng được chọn.** Sai người, không thấy dòng đúng, hoặc thấy 2 dòng cùng tên thì dừng, **không bấm Thực thi**.
- Bước phải gửi cho một người cụ thể (Bình gửi Thảo) mà trang không có cửa sổ Chọn người: dừng, hỏi người dùng, không đoán.
- **Khác Việt Yên:**
  - Bình không tự chuyển "5. Trả kết quả" cho chính mình mà gửi Thảo.
  - Lãnh đạo chuyển bước 4 cho Bình, không phải người đã nhập đơn.
- Một hồ sơ Chrome chỉ đăng nhập **một** tài khoản. Thảo, Bình và lãnh đạo dùng hồ sơ Chrome riêng.

---

## 4. Thư mục đẩy lên (hồ sơ quét)

### 4.1 Cấu trúc

Mỗi thửa có **một TB riêng**, thay cho cách Việt Yên dùng một TB cho nhiều thửa. Đơn đăng ký là **một file `DDK.pdf`** cho cả hồ sơ.

```
<thư mục hồ sơ>/            ← tên thư mục ⟨CẦN XÁC NHẬN⟩ (số TB? số biên nhận? tên chủ?)
  DDK.pdf                   ← đơn đăng ký của cả hồ sơ (1 file)
  TBT 18_35.pdf             ← TB của thửa 35, tờ 18
  TBT 18_82.pdf
  …                         ← mỗi thửa đúng 1 file TBT
```

Thư mục mẫu người dùng gửi (01/12/2026) là một hồ sơ có 14 thửa, gồm 15 file:

```
TBT 72_163.pdf   TBT 65_201.pdf   TBT 64_686.pdf   TBT 65_154.pdf   TBT 63_426.pdf
TBT 57_370.pdf   TBT 57_368.pdf   TBT 56_758.pdf   TBT 57_123.pdf   TBT 56_256.pdf
TBT 56_242.pdf   TBT 18_82.pdf    TBT 18_35.pdf    TBT 18_149.pdf   DDK.pdf
```

### 4.2 Quy tắc đặt tên

- **TB:** `TBT` + 1 dấu cách + `<số tờ>` + `_` + `<số thửa>` + `.pdf`, ví dụ `TBT 72_163.pdf`.
  - Tờ trước, thửa sau. Trong cả 14 file mẫu, số đứng trước luôn nhỏ hơn hoặc bằng 72, số đứng sau có tới 758, nên đọc là tờ_thửa.
  - Không thêm số 0 ở đầu, không thêm chữ khác.
- **Đơn:** đúng tên `DDK.pdf`.
- Số tờ/thửa trong tên lấy theo **dòng "Thửa đất số … Tờ bản đồ số …" in trên chính TB đó**.
- Không còn giới hạn 100 ký tự và không phải chia cặp như Việt Yên (mục 3.10 của skill Việt Yên), vì tên đã ngắn.

### 4.3 TB từng thửa

- TB từng thửa là **văn bản riêng do xã lập và ký**. **Không tự cắt một TB nhiều thửa thành nhiều file `TBT`**, vì một TB nhiều thửa không thành TB từng thửa. Gặp TB nhiều thửa thì báo người dùng.
- Nhận file scan gộp nhiều TB từng thửa (thường mỗi TB 1 trang):
  1. Tách theo trang đầu của mỗi TB (trang có tiêu đề "THÔNG BÁO…", mã trang `T`).
  2. Đọc thửa và tờ trên từng TB rồi đặt tên.
  3. TB dài hơn 1 trang thì giữ đủ các trang của TB đó.

### 4.4 Kiểm tra trước khi đẩy lên

1. Có **đúng 1** file `DDK.pdf`.
2. Số file `TBT` bằng số thửa của hồ sơ, tức "Tổng số thửa đất" hoặc số dòng danh sách thửa trên đơn.
   - Lệch thì liệt kê thửa thiếu TB và TB dư.
   - Dòng gạch và dòng viết tay trên đơn: liệt kê riêng, hỏi người dùng.
3. **Mỗi tờ_thửa trên đơn có đúng 1 TB, và mỗi TB khớp một thửa trên đơn.** Hai file trùng tờ_thửa là lỗi, phải báo.
4. Tên chủ và CCCD trên từng TB khớp với đơn và thẻ. Số tờ/thửa trong tên file khớp số in trên TB.
5. File mở được, trang thẳng, khổ A4. Không lẫn trang của hồ sơ khác.
6. Toàn đường dẫn ngắn hơn 260 ký tự (giới hạn của Windows). Không có file lạ trong thư mục.

---

## 5. Lưu kho hồ sơ quét (Bình, trong bước 5 tác vụ)

Thao tác trên trang giống Việt Yên (README dự án VBDLIS Auto, mục 6.3, Tác vụ 3): bấm nút **+**, **Thêm tập tin**, chọn loại hồ sơ quét, điền Mô tả và Tên giấy tờ, Lưu, tải file lên, cuối cùng bấm **Cập nhật**.

Khác Việt Yên:

- **Mỗi file một mục:** 1 mục cho `DDK.pdf` và 1 mục cho từng file `TBT`. Hồ sơ có n thửa thì có **1 + n** mục.
- **Loại hồ sơ quét:** `DDK.pdf` chọn "Đơn đăng ký"; `TBT …` chọn "Thông báo xác nhận kết quả đăng ký". Đây là 2 giá trị có sẵn trong danh sách loại của VBDLIS (README dự án VBDLIS Auto, mục 6.3, Tác vụ 3), dùng chung cho các xã. Chỉ hỏi lại khi trang của Bắc Lũng không có 2 loại này.
- **Mô tả và Tên giấy tờ đặt theo số tờ, số thửa** thay cho tên mặc định. Ở Việt Yên, hai ô này ghi đúng tên loại, ví dụ "Đơn đăng ký".
  - TB: lấy tên file bỏ `.pdf`, ví dụ `TBT 72_163` ⟨CẦN XÁC NHẬN dạng chữ chính xác⟩.
  - DDK: ⟨CẦN XÁC NHẬN⟩, chọn 1 trong 2 cách:
    - (a) tải 1 lần, tên ghép mọi tờ_thửa của hồ sơ;
    - (b) tải lặp lại cho từng thửa, mỗi lần tên `DDK <tờ>_<thửa>`.
- **Kiểm sau khi Cập nhật:** số dòng trong bảng file trên trang bằng số mục cần có. Mỗi TB đúng tên tờ_thửa. Không dòng nào trùng.

---

## 6. Ghép TB từng thửa với đơn thành thư mục đẩy lên

Theo khung G1–G9 của Việt Yên (khung gốc và lỗi đã gặp ở Phụ lục B, mã loại trang ở Phụ lục A, script ở Phụ lục C), đổi phần đặt tên và đầu ra:

1. **Kiểm kê:** số file, số trang, số đơn, số TB.
2. **Render, OCR, phân loại trang** theo mã D, K, 5, C, T, ? (Phụ lục A, mục 2.4; script ở Phụ lục C).
3. **Đọc từng TB:** số TB, họ tên, CCCD, dòng "Thửa đất số … Tờ bản đồ số …". Ô bị dấu đỏ che thì phóng to; chỉ điền theo đơn khi phần nhìn thấy khớp, và phải ghi chú "điền theo đơn".
4. **Đọc đơn:** chủ (tên in và tên sửa tay), CCCD, "Tổng số thửa đất", danh sách thửa (cả dòng gạch và dòng viết tay), thẻ CCCD.
5. **Ghép:** đưa từng TB vào đơn có cùng chủ (CCCD hoặc tên) và có thửa đó.
   - Mỗi thửa trên đơn phải có 1 TB.
   - Một người có nhiều đơn thì xét theo thửa, không chỉ theo chủ.
6. **Xem bằng mắt** các trường hợp: tên lệch, thửa lệch hoặc thiếu, TB không có đơn, đơn thiếu TB, ô bị dấu che, trang lạc.
7. **Dựng thư mục** theo mục 4.1:
   - `DDK.pdf` sao nguyên file đơn.
   - Mỗi TB tách trang, đặt tên `TBT <tờ>_<thửa>.pdf`.
   - Kiểm theo mục 4.4.
8. **Excel đối chiếu**, sheet "Doi chieu", gồm các cột: Thư mục · Họ tên (theo TB) · CCCD · Tổng thửa trên đơn · Số file TBT · Danh sách tờ_thửa · Thửa thiếu TB · TB dư · File đơn gốc – trang · File TB gốc – trang · Ghi chú.
9. **Báo cáo:** kết quả chính trước, ví dụ "Đã dựng 25 thư mục, 180 TB, 180 thửa". Sau đó là mục "Cần anh/chị xem", mỗi dòng một việc, kèm đường dẫn thư mục kết quả.

---

## 7. Làm TB mới cho Bắc Lũng

Chỉ làm khi đã có đủ Excel đối chiếu, mẫu TB 1 thửa, cách đánh số TB và cách ghi địa chỉ (mục 2). Khung làm giống Việt Yên (B0–B11, Phụ lục D có mã nguồn). Khác Việt Yên:

- **Luôn dùng mẫu 1 thửa: mỗi thửa một TB**, không dùng mẫu nhiều thửa.
- Hồ sơ dùng chung hay riêng (mẫu 1 thửa) theo Phụ lục A, mục 3.4.
- Đầu ra đặt tên `TBT <tờ>_<thửa>.docx/.pdf`. Mỗi TB phải vừa 1 trang.
- Số tờ/thửa lấy theo Excel của Bắc Lũng. **Không dùng các mức cộng +155 hay +230 của Việt Yên.**
- Không còn chuỗi `KH 2959.07777…` của Việt Yên trong tên file. Mã script ở Phụ lục D (B.5) đang sinh tên theo chuỗi đó, nên phải sửa lại.

---

## 8. Ảnh hưởng tới app VBDLIS Auto (đã sửa ở np_lib v44, trừ tài khoản theo vai)

**Cập nhật 01/12/2026:** app đã chạy thật A+B cho Bắc Lũng (2 hồ sơ, 13 thửa, thư mục `TB <số>/DDK.pdf + TBT <tờ>_<thửa>.pdf`, tài khoản `<tk-chuyen-vien>`, tới ◐ Đã chuyển LĐ). Vậy các dòng `config.py` (Phường/Xã, lãnh đạo), `scan_dir.py`, `validator.py` ở bảng dưới đã sửa ít nhất cho giai đoạn A+B. Giai đoạn C (1 + n mục Lưu kho, Bình gửi Thảo) **chưa chạy thật**. Cách lập dữ liệu và chạy app: skill `lap-excel-vbdlis-bac-lung` mục 8.

**Cập nhật 03/12/2026 (np_lib v44):** app Bắc Lũng tách riêng ở `bac-lung/app_python/` trong repo này (bản Việt Yên giữ nguyên ở `viet-yen/app_python/`). Người dùng chốt: nghiệp vụ **giống Việt Yên**, chỉ khác bước tải file – Lưu kho đẩy Đơn đăng ký + **từng Thông báo thửa**. Giai đoạn C mới thử trên trang giả lập, **chưa chạy thật**. Cột «v44» ở bảng dưới ghi tình trạng từng chỗ.

Bắc Lũng chạy riêng bằng **app VBDLIS Auto** (`D:\Phường Việt Yên\10_VBDLIS_WINFORM_SELENIUM`). Tiện ích Chrome "VBDLIS Điền Nhanh" (`08_VBDLIS_DIEN_NHANH`) **chỉ để tham khảo, gợi ý nghiệp vụ**. Không dùng tiện ích để chạy hồ sơ Bắc Lũng và không sửa tiện ích cho Bắc Lũng (người dùng chốt 01/12/2026).

App không có bước Lãnh đạo. Lãnh đạo tự ký trên VBDLIS và tự chuyển bước 4 cho Bình. Trong lúc đó app chỉ chờ: hồ sơ hiện "Đang chờ Lãnh đạo (◐)", mã W-CHOHOSO-LD.

Các chỗ phải sửa để chạy Bắc Lũng (lập 01/12/2026, khi app còn chạy theo Việt Yên) và tình trạng ở v44:

| Chỗ | Hiện tại (Việt Yên) | Cần cho Bắc Lũng | v44 (03/12/2026) |
|---|---|---|---|
| `config.py` | `phuong_xa`, `quy_trinh = "XA_KH2959"` cố định; `tai_khoan` chỉ 1 chuyên viên | Bộ thông số theo xã; tài khoản theo vai: Thảo (giai đoạn B và bước cuối), Bình (giai đoạn C); giai đoạn A (tiếp nhận) ⟨CẦN XÁC NHẬN: ai tiếp nhận⟩. Tài khoản lãnh đạo chỉ để chọn ở cửa sổ Chọn người cuối giai đoạn B | **Một phần.** Xã đã đúng: Phường/Xã `7498`, quy trình `BNI_XA_KH2959_DK_KCG`. Tài khoản **chưa** tách theo vai, vẫn như Việt Yên: `tai_khoan` (người đăng nhập), `tk_chuyen_vien` (nhận ở «2. Chuyên viên» và «5. Trả kết quả»), `tk_lanh_dao` (nhận ở «3. Lãnh đạo UBND xã») |
| `parsing.py`, `validator.py` | `PREFIX_SBN = "KH 2959.07777."`, `SBN_RE`, mã lỗi T04 | Mẫu số biên nhận lấy theo xã | **Xong.** Số biên nhận 15 chữ số (`SBN_SO_RE`) do VBDLIS cấp lúc Lưu ở Tiếp nhận, nên Excel để trống được; sai định dạng → T04. Dạng `KH 2959.07777.…` vẫn nhận |
| `scan_dir.py` | Chỉ nhận thư mục `TB <số>`; tên file phải có chữ `DDK` hoặc `TBXN`. File `TBT 72_163.pdf` **bị bỏ qua** (lỗi P06) | Nhận `TBT <tờ>_<thửa>.pdf`, nhiều TB trong một hồ sơ; nhận tên thư mục theo quy ước Bắc Lũng | **Xong.** Nhận `TBT <tờ>_<thửa>.pdf` và `CHUACOGIAY_…_<tờ>_<thửa>-TB[_signed].pdf`, tìm theo tờ/thửa khắp thư mục gốc (sâu tối đa 3 tầng); 1 hồ sơ nhận n Thông báo. Đơn đăng ký vẫn phải nằm trong thư mục `TB <số>` |
| `validator.py`, hàm `_check_files` | Một hồ sơ có hơn 1 file cùng loại thì báo P07 ("app lấy file đầu") | Cho phép n file TB (n = số thửa) mà không báo P07; thay bằng kiểm số file TB bằng số thửa, không trùng tờ_thửa (mục 4.4) | **Gần xong.** P07 chỉ còn cho Đơn đăng ký; thiếu Thông báo của thửa nào → P01 (chặn); Thông báo không thuộc thửa của TB → P04. **Chưa** báo khi 2 file trùng tờ_thửa: app lấy 1 file, ưu tiên bản ký số |
| Giai đoạn C (Lưu kho hồ sơ quét) | 2 mục, Mô tả và Tên giấy tờ là tên loại | 1 + n mục, Mô tả và Tên giấy tờ theo tờ_thửa (mục 5) | **Xong, chưa chạy thật.** 1 + n dòng: Đơn đăng ký rồi `TBT <tờ>_<thửa>` theo thứ tự thửa; Tên giấy tờ = Mô tả; cột Loại lấy từ 2 ô ở tab Cài đặt |
| Chuyển bước sau Kết ISO | Cùng tài khoản chuyển "5. Trả kết quả" rồi Trả hồ sơ | Bình chuyển cho Thảo; Thảo làm bước cuối. Tách giai đoạn C thành C1 (Bình) và C2 (Thảo) | **Không làm** (giữ như Việt Yên theo người dùng chốt): tài khoản đang đăng nhập chuyển «5. Trả kết quả» cho `tk_chuyen_vien`, rồi mở lại hồ sơ và Trả hồ sơ. Không tách C1/C2 |

Mã app Bắc Lũng: `bac-lung/app_python/` trong repo này (hướng dẫn ở `README.md`, mô tả chức năng ở `CHUC_NANG.md` cùng thư mục). Muốn tách tài khoản theo vai (Thảo / Bình, C1 / C2) thì làm sau khi người dùng trả lời các mục ⟨CẦN XÁC NHẬN⟩ ở mục 9.

---

## 9. Việc chờ người dùng trả lời

1. Tên tỉnh/TP ghi kèm "xã Bắc Lũng" trên văn bản. (Ô Phường/Xã, mã quy trình và số biên nhận đã biết từ lần chạy thật 01/12/2026, mục 2.)
2. Ai tiếp nhận hồ sơ (bước 1)?
3. Lãnh đạo chuyển bước 4 cho Bình, đúng không?
4. "Lãnh đạo duyệt ISO": có thêm một lần duyệt sau khi Bình Kết ISO không?
5. Khi Bình chuyển "5. Trả kết quả", trang có hiện cửa sổ Chọn người để chọn Thảo không? Nếu không, Bình gửi Thảo bằng cách nào?
6. "Thảo làm nốt bước cuối lãnh đạo": Thảo Trả hồ sơ, hay Thảo chuyển hồ sơ lên lãnh đạo?
7. Tên thư mục của mỗi hồ sơ trong thư mục đẩy lên.
8. Số tờ trong `TBT <tờ>_<thửa>` là 2 cấp hay 3 cấp; có Excel quy đổi không?
9. Mỗi thửa một số TB riêng, hay dùng chung số?
10. Tên đặt cho DDK khi Lưu kho hồ sơ quét (mục 5: cách a hay b), và dạng chữ chính xác cho TB.
11. Excel đối chiếu, mẫu TB 1 thửa, người ký, cách ghi địa chỉ thửa (nếu phải làm TB mới).

---

## 10. Nhật ký

- **01/12/2026 (chạy thật):** app VBDLIS Auto chạy A+B trên https://bgi.mplis.gov.vn (tài khoản `<tk-chuyen-vien>`, luồng L2) cho 2 hồ sơ đợt «Bắc Lũng (chưa làm)»: TB 9356 (12 thửa, SBN 7498120260xxxxx) và TB 9628 (1 thửa, SBN 7498120260xxxxx), cả hai ◐ Đã chuyển LĐ `<tk-lanh-dao>`. Biết thêm: ô Phường/Xã, quy trình, mẫu SBN, tài khoản lãnh đạo (mục 2); «Đã ký số» tự hiện ✓ khi PDF đã ký; thửa đã có trong CSDL thì chọn từ «Tra cứu thửa đất»; sau khi chuyển lãnh đạo hồ sơ rời khỏi «Xử lý công việc» của chuyên viên. Chờ lãnh đạo ký để chạy C.
- **01/12/2026:** người dùng chốt: tiện ích Chrome Điền Nhanh chỉ để gợi ý nghiệp vụ; Bắc Lũng chạy riêng bằng app VBDLIS Auto (mục 8).
- **01/12/2026:** lập file từ skill `ho-so-dat-dai-viet-yen` (bản 22/11/2026) và mô tả nghiệp vụ Bắc Lũng của người dùng (mục 3.1). Thêm thư mục mẫu 14 thửa (mục 4.1). Chưa làm hồ sơ Bắc Lũng nào.

---

# PHẦN CHÉP TỪ SKILL VIỆT YÊN

Các phụ lục dưới đây chép nguyên văn từ `D:\Phường Việt Yên\HỖ TRỢ VẤN ĐỀ AI\SKILL_ho-so-dat-dai-viet-yen.md` (bản 22/11/2026), chỉ hạ cấp tiêu đề cho khớp file này và thay tên người dân trong ví dụ bằng `[người A]`, `[người B]` (dữ liệu cá nhân của Việt Yên, không chép sang). Khi dùng cần nhớ:

- Tiêu đề có `[VY]` giữ nguyên số mục của file Việt Yên.
- Số mục và số phụ lục nhắc tới bên trong phần chép (ví dụ "mục 2.1", "Phụ lục B.6", "Phụ lục D") là **số của file Việt Yên**, không phải của file này.
- Ví dụ có TDP Tĩnh Lai, Lý Nhân, Trung Xuân, số TB 1608–2629, quy đổi +155 hoặc +230, chuỗi `KH 2959.07777`, người ký là Phó Chủ tịch UBND phường Việt Yên, địa danh "Việt Yên, ngày…": **đều là của Việt Yên, không áp dụng cho Bắc Lũng.**
- Trong script: `TO_MIN, TO_MAX = 150, 260` (dải tờ Tĩnh Lai) phải đổi theo dải tờ Bắc Lũng. `split_long.py` không cần cho Bắc Lũng. B.5 (sinh TBXN) sinh tên `KH 2959.07777…` và địa danh Việt Yên, phải sửa trước khi dùng. Đường dẫn `/home/claude/…`, `/mnt/user-data/…` là của sandbox claude.ai.
- Chỗ nào trái mục 1–9 ở trên thì theo mục 1–9.

---

## Phụ lục A. Quy tắc đọc hồ sơ dùng chung (chép từ Việt Yên mục 2.4, 3.1–3.4, 3.7, 3.8)

#### [VY] 2.4 Hồ sơ scan: thứ tự trang và mã loại trang

**Thứ tự trang trong một bộ** (mỗi đơn thường 3–6 trang):
1. Đơn đăng ký (D).
2. Danh sách các thửa đất (K): chỉ có khi nhiều thửa, có thể 2 trang trở lên, thường xoay ngang.
3. Mẫu 15a "Danh sách những người sử dụng chung…" (5).
4. CCCD (C): có thể nhiều thẻ, mặt trước hoặc sau, thẻ mẫu cũ "CĂN CƯỚC CÔNG DÂN" hoặc mẫu mới "CĂN CƯỚC".

**Mã loại trang thống nhất** (dùng cho mọi quy trình và cả hai bộ script):

| Mã | Loại trang |
|---|---|
| D | Đơn đăng ký đất đai (trang đầu mỗi đơn, "ĐƠN ĐĂNG KÝ ĐẤT ĐAI", "Kính gửi") |
| K | Danh sách các thửa đất (trang tiếp theo không có tiêu đề hay bị xếp `?`) |
| 5 | Mẫu 15a, danh sách những người sử dụng chung |
| C | Thẻ CCCD |
| T | TBXN ("THÔNG BÁO KẾT QUẢ…"), chỉ gặp khi trong file lẫn trang TBXN |
| ? | Khác/không nhận ra (ảnh thẻ OCR kém thường rơi vào đây) |

- Skill ghép/kiểm tra cũ dùng mã **D/L/C/T/c/.** (L = danh sách thửa, C = mẫu 15a, c = CCCD, `.` = khác). `classify.py` ở Phụ lục A đã đổi sang mã thống nhất; file `types.json`/`cls.json` và ghi chép cũ có thể còn mã cũ (ví dụ `D.C..` = `D?5??`).

#### [VY] 3.1 Người đứng tên trên TBXN

**Khi làm TBXN mới:**
1. Họ tên và số CCCD lấy theo THẺ CCCD trong bộ: IN HOA, đúng dấu trên thẻ. Đây là chốt "lấy theo CCCD", thay cho quy tắc cũ "theo tên viết tay".
2. Tên in bị gạch và có tên viết tay thay (kể cả ghi "(đã mất) …"): vẫn lấy theo người có thẻ.
3. Thẻ kèm đơn là của người khác chủ đơn in: TBXN ghi theo người có thẻ ("sửa theo CCCD của người có sẵn"). Ghi chú và báo lại.
   - Ví dụ TB 2368: đơn in [người A], thẻ kèm theo là của [người B], nên TBXN ghi [người B].
4. Đơn ghi nhiều người (A + B + C) nhưng chỉ có 1 thẻ: TBXN ghi người có thẻ. Nếu là mẫu 1 thửa thì ghi "sử dụng chung".
5. Không có thẻ, hoặc thẻ nhòe không đọc được: tên theo đơn, CCCD để "…", báo lại.
6. Dấu tên trên thẻ mờ, không chắc: giữ theo đơn và hỏi người dùng.
7. Hồ sơ người dùng bảo xoá (ví dụ chủ đi nước ngoài, không có CCCD): bỏ khỏi bộ và đánh lại số (mục 3.6).
8. Nhiều người chung quyền: mục 1 của TBXN ghi người có thẻ (thường là người ký).
9. Quy tắc cũ đã bị THAY, không dùng nữa:
   - "Tên viết tay bên cạnh thì theo ghi tay, kể cả khi dấu khác thẻ" (Tưởng/Tường, Mỹ/Mỳ, Tuyền/Tuyến, Bảy/Bẩy). Nay theo thẻ.
   - "Người ký không có CCCD thì bỏ bộ; CCCD không khớp ai thì bỏ bộ". Nay không bỏ: vẫn lập TB theo người có thẻ (hoặc tên theo đơn nếu không có thẻ) và báo. Chỉ bỏ hoặc tạm gác khi người dùng chỉ đạo.

**Khi ghép TBXN đã có:** không sửa TBXN; người đứng tên và CCCD trong Excel đối chiếu lấy theo TBXN. Các TBXN cũ có khi cấp cho người viết tay trên đơn (tên in bị gạch): chỉ ghi chú "Đơn in X, viết tay Y – khớp TBXN" (mục 7.2). Tên in trên TBXN sai dấu so với CCCD thì chỉ báo.

**Khi kiểm tra sai sót:** so tên trên thẻ với người đứng tên, so số CCCD viết trên đơn với số trên thẻ; lệch thì báo (mục 6).

#### [VY] 3.2 Danh sách thửa

**Khi làm TBXN mới:**
1. Chỉ lấy các dòng IN SẴN trong bảng. Dòng bị gạch hoặc đánh X VẪN LẤY (chốt 21/11, thay quyết định xoá dòng gạch trước đó).
2. Thửa hoặc dòng viết tay thêm vào bảng: KHÔNG lấy, nhưng liệt kê trong báo cáo.
3. Số tờ/thửa trên TBXN và trong tên file là số 2 cấp tra theo Excel.
4. Số thửa trên TBXN bằng số dòng lấy được. Nếu khác "Tổng số thửa đất" ghi trên đơn thì ghi chú và báo.
   - Ví dụ: đơn ghi 11 thửa, bảng in chỉ có 10 dòng thì lập 10 thửa.
5. Ô số thửa/tờ bị mất (ảnh bị cắt): có thể suy từ diện tích + mục đích trong Excel (cùng tờ, cùng chủ). Phải đánh dấu "suy" và báo.
6. Dân gạch hoặc ghi thêm vào phần địa chỉ (tên xứ đồng): địa chỉ vẫn theo bản in/Excel; báo để người dùng quyết.
7. Đơn ghi kiểu "7 + 1 = 8": tính theo phần in (7) và ghi chú.

**Khi ghép TBXN đã có:** danh sách thửa theo TBXN, đúng thứ tự. Dòng bị gạch trên đơn nhưng TBXN vẫn ghi: giữ theo TBXN, ghi chú. Viết tay thêm thửa hoặc "còn thiếu thửa…" dưới bảng mà TBXN không có: chỉ ghi chú; TBXN đã ghi dòng viết tay vào thì ghi "TBXN đã ghi vào". Hợp lệ khi STT liên tục 1..N và N = "Tổng số thửa".

**Khi kiểm tra sai sót:** đọc và liệt kê cả dòng bị gạch/X và dòng viết tay. Số "dòng còn hiệu lực sau khi bỏ dòng gạch" trong file `KIEM_TRA_DON_…`, Phụ lục C và Phụ lục D.4 được lập TRƯỚC chốt 21/11; nay khi lập TBXN thì dòng gạch vẫn lấy (điểm 1 ở trên).

#### [VY] 3.3 Diện tích và mục đích (bảng nhiều thửa)

- Điền cột "Diện tích (m2)" và "Sử dụng vào mục đích" theo số dân ghi trên tờ kê khai, có đối chiếu Excel.
- Thực tế qua 3 đợt, mọi chỗ "lệch" đều do OCR đọc sai: mất dấu phẩy (25332 / 253,2), đọc nhầm số (2372,3 / 2572,3). Vì vậy:
  - Đơn khớp Excel: điền theo Excel.
  - Lệch thật: điền theo đơn và báo.
- Tự kiểm tra các giá trị không chắc bằng mắt, rồi báo danh sách.

#### [VY] 3.4 Mẫu 1 thửa: chung hay riêng

- Từ 2 người trở lên (đơn ghi nhiều người, có 15a nhiều người, hoặc có 2 CCCD trở lên): sử dụng chung = diện tích, riêng = 0.
- 1 người: sử dụng riêng = diện tích, chung = 0.
- Diện tích quản lý = diện tích.

#### [VY] 3.7 Trùng và thiếu

- **Cùng 1 thẻ CCCD ở 2 bộ** (một chủ có 2 đơn, vợ/chồng, chụp nhầm): vẫn làm, nhưng liệt kê.
- **Cùng (tờ, thửa) ở 2 bộ hoặc 2 file:** hỏi người dùng, vì thường là scan 2 lần.
- **Nghi trùng với đợt trước** (ví dụ 2398/2424 với TB 1669/1690): báo lại.
- **Hồ sơ lỗi nặng** (không xác định được chủ hoặc thửa): hỏi trước khi cấp số. Lỗi nhỏ thì vẫn lập và ghi chú.
- **TDP thiếu hồ sơ:** chỉ lấy hồ sơ dư của TDP khác khi người dùng chỉ đạo (ví dụ TB 2667 "lấy tạm Trung Xuân").
- **Khi ghép:** cùng một người nhiều đơn hoặc nhiều TB thì kiểm không trùng thửa; trùng hoàn toàn với hồ sơ đã làm thì cả hai vẫn làm thư mục, có ghi chú, và báo (ví dụ 2017 = 1621, mục 7.2). Thửa trùng giữa 2 TB thì báo người dùng.

#### [VY] 3.8 Điền CCCD vào đơn và Mẫu 15a

1. **Mục 1b của đơn** ("Giấy tờ nhân thân/pháp nhân (3): CCCD: ……") còn trống: in số CCCD ngay sau chữ "CCCD:".
   - Chỉ in khi thẻ đúng là của chủ đơn.
   - Thẻ là của người khác: để trống 1b, chỉ ghi người đó vào 15a.
   - Dân đã ghi số: giữ nguyên.
2. **Ai được ghi vào Mẫu 15a:**
   - Ghi MỌI người có thẻ CCCD trong bộ (mỗi đơn có thể nhiều thẻ). CHỈ ghi người có CCCD.
   - Người khác có tên trên đơn (người ký, người đồng sử dụng) mà có thẻ trong bộ: thêm vào.
   - Có tên trên đơn nhưng không có thẻ: không ghi, báo lại.
   - Người có thẻ nhưng không có tên trên đơn (Lý Nhân bộ 13, 95, 96): đã ghi vào 15a, đang chờ người dùng xác nhận.
3. **Cách điền:**
   - Chỉ điền ô TRỐNG ở 4 cột: Họ tên (IN HOA theo thẻ) | Năm sinh (theo thẻ) | Loại giấy tờ ("CCCD") | Số.
   - Chữ dân đã viết và dòng bị gạch: giữ nguyên.
   - Dân ghi số khác số trên thẻ: giữ chữ dân, báo lại.
4. **Định dạng chữ điền thêm:**
   - Màu xanh RGB(20,40,160).
   - Font Liberation Sans (đủ dấu tiếng Việt, gọn hơn DejaVu), khoảng 22 px ở 150 dpi.
   - Căn trái trong ô, căn giữa theo chiều dọc.
   - Bản in là thang xám; bản màu các trang đã điền xuất riêng.
5. **Không điền, báo chụp lại:** trang 15a bị tay che hoặc chụp hỏng; thẻ nhòe.
6. **Thẻ chụp nhầm:** thẻ trong bộ nhưng là của chủ đơn bộ khác thì không thêm, báo lại.
7. **Năm sinh:** lấy từ thẻ. Nếu chỉ có số CCCD:
   - Chữ số thứ 4 là 0 hoặc 1 → 19xx; là 2 hoặc 3 → 20xx.
   - Hai chữ số cuối của năm là chữ số thứ 5–6.

---

## Phụ lục B. Quy trình GHÉP, KIỂM TRA và lỗi đã gặp (chép từ Việt Yên mục 5–7)

### [VY] 5. Quy trình GHÉP: ghép TBXN đã có với đơn (DDK) (bước G1–G9)

**G1. Kiểm kê:** số file, số trang (pypdf), dải số đơn và TB (thiếu/trùng).

**G2. Render + OCR từng trang:**
- Render: `pdftoppm -r 100 -gray` cho tất cả trang; trang cần đọc số dùng `-r 150`/`300`.
- Xoay: `ocr_page.py` dùng OSD, nếu kém thì thử 4 chiều, chọn chiều có nhiều từ khóa nhất. Lưu `*.u.png`, `*.txt`, `*.rot`.
- Chạy nền: `nohup … &` + `xargs -P8` + file cờ `done.flag`, chờ bằng vòng lặp sleep. 446 trang mất khoảng 10 phút.
- Số tiến trình: `-P8` đã chạy được với ảnh xám 100 dpi nhẹ. PDF nặng hoặc ảnh chụp điện thoại thì chỉ chạy tối đa 2 tiến trình để tránh hết RAM; mỗi tiến trình dùng file tạm riêng.

**G3. Phân loại trang** bằng `classify.py`: D = đơn, K = danh sách thửa, 5 = mẫu 15a dùng chung, T = TBXN, C = CCCD, `?` = khác (ảnh thẻ OCR kém thường rơi vào đây). Mã cũ xem mục 2.4.
- Đếm số trang D phải bằng số đơn. Thiếu thì xem contact sheet bằng mắt (đã gặp 78/80, phải gán tay 2 trang).

**G4. Đọc TBXN:**
- Trang đầu: số TB, họ tên, CCCD, tổng số thửa; TB 1 thửa thì đọc dòng "Thửa đất số … Tờ bản đồ số …".
- Danh sách thửa: OCR word-box (`ds_words.py`, psm 6/11/4 gộp, lọc tờ 2 cấp trong dải) cho kết quả thô, **sau đó đọc bằng mắt toàn bộ qua montage** (cột STT/Thửa/Tờ, 6 trang mỗi ảnh), ghi `TB|thửa/tờ …` vào file text.
  - `ds_words.py` đặt sẵn dải tờ `TO_MIN, TO_MAX = 150, 260` (Tĩnh Lai). TDP khác thì sửa dải cho đúng (ví dụ Lý Nhân có tờ 2 cấp đến 268, Trung Xuân tờ 188–213).
- Ô dưới dấu đỏ thì crop zoom 2×.
- Hợp lệ khi STT liên tục 1..N và N = "Tổng số thửa".

**G5. Đọc đơn:**
- Tên in và tên sửa tay, CCCD viết tay (dải họ tên + CCCD cắt từ trang 1 ở 150 dpi, ghép 16 đơn mỗi ảnh để đọc bằng mắt).
- Tổng số thửa, hoặc thửa/tờ nếu 1 thửa (mục 2 của đơn, đánh máy nên OCR đọc được).
- Bảng danh sách thửa (đọc bằng mắt, ghi cả dòng bị gạch X).
- Thẻ CCCD: OCR vùng MRZ (`card_ocr2.py`: `IDVNM\d{10}(\d{12})`, tên `HO<<TEN<DEM`).

**G6. Ghép:**
- Thứ tự đơn thường trùng thứ tự TB, nên ghép tuần tự rồi kiểm các mốc: tên, CCCD, tổng thửa, và thửa (tờ quy đổi theo mục 2.1, Tĩnh Lai +155) phải khớp.
- Lệch ở đâu thì dò quanh đó. Khó thì dùng điểm = 3×số thửa trùng + điểm tên, gán 1–1.

**G7. Xác minh bằng mắt** các ca sau: tên không khớp; thửa không khớp hoặc thiếu; TB/đơn cùng CCCD; ô bị dấu che; dòng gạch hay viết tay thêm trên đơn; trang lạc.

**G8. Dựng hồ sơ:**
- TBXN dùng img2pdf từ JPEG gốc (hoặc tách trang bằng pypdf). DDK sao chép nguyên file đơn (`shutil.copyfile`).
- Làm Excel đối chiếu, chia tên dài (mục 3.10), ZIP, kiểm tra lại (đếm TB, đếm thửa, md5 bản sao = file gốc, `unzip -tq`).

**G9. Báo cáo:**
- Kết quả chính trước ("Đã ghép đủ 120/120 TB, 510 thửa").
- Bảng ngắn, rồi mục "Cần anh/chị xem" (từng dòng một).
- Gửi file (trên claude.ai bằng SendUserFile; trên máy người dùng thì báo đường dẫn thư mục kết quả), ghi rõ là bản thay thế nếu có.

#### [VY] 5.1 Kết quả giao khi ghép

```
HO_SO_<TDP>_<đầu>-<cuối>/
  TB 1608/  KH 2959.07777.174.447-174.459.TBXN.pdf
            KH 2959.07777.174.447-174.459.DDK.pdf
  …
  _BAN_SCAN_TRUNG/            (nếu có)
  _DON_CHUA_CO_TBXN/          (nếu có; bỏ thư mục khi rỗng)
  BANG_DOI_CHIEU_<TDP>_<đầu>-<cuối>.xlsx
```
- **Excel sheet 1 "Doi chieu TB-DDK":** Số TB · Họ tên (TBXN) · CCCD · Số thửa · Danh sách tờ.thửa trên TBXN (2 cấp) · Tờ trên ĐĐK (3 cấp) · File đơn gốc – trang · TBXN gốc – trang · Thư mục · Tên file TBXN · Tên file DDK · Độ dài tên TBXN · Ghi chú.
- **Sheet 2 "Don chua co TBXN".**
- **ZIP:** mỗi file **< 400 MiB** (giới hạn gửi file). Vượt thì chia theo dải số TB, tên `HO_SO_<TDP>_phanK_<đầu>-<cuối>.zip`, phần 1 chứa Excel. Kiểm `unzip -tq` và đếm số file TBXN = DDK. Người dùng từng chọn "chia 2 file ZIP" thay vì 1 file 460 MB.

---

### [VY] 6. Quy trình KIỂM TRA: "kiểm tra dữ liệu sai sót" một bộ đơn (chưa có TBXN) (bước K1–K8)

Đã làm cho bộ Tĩnh Lai 2354–2467 (114 đơn, 446 trang), kết quả 56 mục ở 47 đơn (Phụ lục C). Các bước:

**K1. Kiểm kê:** đủ dải số, không trùng số, đếm trang và loại trang mỗi đơn (`types.json`, VD `D?5??`, mã cũ `D.C..`).

**K2. Đọc bằng mắt dải họ tên + CCCD** của cả bộ (114 đơn): tên in, tên gạch/sửa tay, CCCD viết tay, "(chết)", "(con trai)"….

**K3. Thẻ CCCD:**
- OCR MRZ ở 220 dpi, lấy số + tên. Trang không ra MRZ thì crop mặt trước thẻ (đã tự xoay) đọc bằng mắt.
- So **số viết trên đơn với số trên thẻ**; lệch thì zoom 300 dpi để xác nhận.
- So **tên trên thẻ với người đứng tên**.

**K4. Mục 2 trang 1:** "Tổng số thửa đất: N", hoặc thửa/tờ/diện tích nếu 1 thửa. Montage 18 đơn mỗi ảnh.

**K5. Danh sách thửa:**
- Montage phần bảng (cột STT…diện tích) và đọc bằng mắt từng dòng, đánh dấu dòng bị gạch (để báo; khi lập TBXN thì dòng gạch vẫn lấy, mục 3.2).
- Tìm chữ viết tay dưới bảng bằng cách đo mực vùng 260 px dưới đường kẻ cuối, rồi crop xem.

**K6. Kiểm tra chéo:**
- (a) Tổng số thửa so với số dòng, và số dòng còn hiệu lực sau khi bỏ dòng gạch.
- (b) Thửa trùng giữa các đơn trong bộ.
- (c) **Thửa và CCCD trùng với các bộ đã làm** (Phụ lục D). Cách này phát hiện được đơn 2398 = TB 1669 và 2424 = TB 1690.
- (d) Cùng một CCCD xuất hiện ở nhiều đơn.
- (e) Thẻ kẹp nhầm người.
- (f) Tờ lạ (VD tờ 1).
- (g) Tên file lệch dấu so với đơn hoặc thẻ.

**K7. Xuất Excel `KIEM_TRA_DON_<TDP>_<dải>.xlsx`:**
- Sheet "Can xem": STT, số đơn, tên file, mức độ Cao/Trung bình/Thấp (tô màu), loại sai sót, chi tiết, cột trống "Phương án xử lý (anh/chị điền)".
- Sheet "Danh sach N don": tên in, sửa tay, tên thẻ, CCCD đơn, CCCD thẻ, số trang, tổng ghi, số dòng, dòng gạch, danh sách thửa/tờ 3 cấp, tờ.thửa 2 cấp (+155), số lỗi, mức cao nhất.
- Sheet "Cung nguoi nhieu don".

**K8. Báo cáo:** nhóm lỗi Cao (trùng hồ sơ, thẻ sai người, danh sách mâu thuẫn), rồi Trung bình, rồi Thấp. Hỏi phương án cho các mục Cao.

---

### [VY] 7. Danh mục lỗi đã gặp và bài học

#### [VY] 7.1 Trên TBXN có sẵn (khi ghép)

- Ô thửa ở dòng 6–7 bị **dấu đỏ che**: điền theo đơn, ghi chú "Ô thửa dòng N bị dấu che – điền X theo đơn". Đã gặp 6 TB ở 1608–1690 và 19 TB ở 1954–2073.
- **Thiếu trang danh sách thửa** (TB 1746 thiếu trang 2, dòng 6–7): lấy 2 thửa theo đơn (477/169, 223/174), ghi chú đậm và báo người dùng.
- **Tên in trên TBXN sai dấu so với CCCD:** 1704 CHEN/THEN, 1716 DỊNH/DINH, 1738 BÍNH/BÌNH, 1624 "ĐẶN" thiếu G. Chỉ báo, đặt tên file theo số thửa nên không ảnh hưởng.
- Một TBXN ghi 2 người (1741). Số thửa có nét gạch ngang trên TBXN (1685).
- Thiếu hẳn TBXN của một số (2035): vẫn để đơn trong `_DON_CHUA_CO_TBXN`, báo cần scan bổ sung. Người dùng gửi bổ sung ngày 20/11 thì ghép vào.
- Trang đơn lẫn trong file TBXN: đưa vào `_BAN_SCAN_TRUNG`.

#### [VY] 7.2 Trên đơn

- Tên in bị gạch, viết tay người khác ("(chết) vợ …", "con trai …"): ở các TBXN cũ đã ghép, TBXN cấp cho người viết tay. Ghi chú "Đơn in X, viết tay Y – khớp TBXN". (Khi làm TBXN mới thì theo thẻ CCCD, mục 3.1.)
- **Dòng bị gạch nhưng TBXN vẫn ghi:** giữ theo TBXN, ghi chú.
- **Viết tay thêm thửa hoặc "còn thiếu thửa…"** dưới bảng (thường không ghi tờ): không có trong TBXN thì chỉ ghi chú. Nếu TBXN đã ghi dòng viết tay vào thì ghi "TBXN đã ghi vào".
- **CCCD kẹp lạc sang đơn khác hoặc cuối bộ trước:** chuyển trang về đúng đơn và ghi chú ở cả hai TB.
- **Thẻ CCCD là của người khác** (vợ/chồng/con, hoặc kẹp nhầm), hoặc đơn để trống CCCD, hoặc ghi sai 1–2 chữ số, thiếu số, đảo số.
- **Cùng một người nhiều đơn hoặc nhiều TB:** kiểm không trùng thửa. Có ca **trùng hoàn toàn với hồ sơ đã làm**:
  - 2017 = 1621 (cùng 14 thửa): cả hai vẫn làm thư mục, có ghi chú.
  - 2398 = 1669 và 2424 = 1690: chờ người dùng quyết.
- **Thửa trùng giữa 2 TB:** 83/170 ở TB 1700 & 1710; 111/182 ở TB 2022 & 1644. Báo người dùng.
- Đơn có 2 bản danh sách khác nhau (2370, 2394); danh sách thiếu dòng so với tổng (đơn 2467 cũ, nay là TB 2466: 14 so với 10); danh sách viết tay với tờ lạ (2363: tờ 1).

#### [VY] 7.3 Kỹ thuật (khi ghép và kiểm tra)

- `ds_allrot2.py` từng **ghi đè ảnh nguồn .jpg**: thay `.png` bằng tên khác, nhưng file .jpg không đổi tên nên bị ghi đè. Luôn ghi file tạm vào `tempfile.gettempdir()` và khôi phục ảnh từ PDF.
- Cách tách ô bằng lưới kẻ (Hough, morphology) **thất bại** với bảng có dấu, bị nghiêng hoặc chụp điện thoại. Word-box OCR ở độ phân giải gốc với psm 6/11/4 gộp cho kết quả tốt hơn. **Đọc bằng mắt qua montage là cách tin cậy cuối cùng.** (Khi làm TBXN mới, dò bảng có chống nghiêng ở Phụ lục B.3 đã chạy được, nhưng vẫn phải soát bằng mắt.)
- OCR dòng bảng đơn khi còn đường kẻ cho chữ rác. Xóa đường kẻ (`unline.py`) cải thiện một phần, nhưng vẫn phải đọc bằng mắt.
- MRZ: regex số 12 chữ số đôi khi bắt nhầm (VD `…895902`). Kiểm bằng dòng `IDVNM…` hoặc mặt trước thẻ. Mã tỉnh khác 024 là bình thường (019, 020, 072, 079).
- Đĩa còn ít thì xóa ảnh render cũ. PDF nặng thì chỉ chạy 2 tiến trình nền để tránh hết RAM.

#### [VY] 7.4 Bài học khi làm TBXN mới và điền CCCD

1. **Dấu tên đọc ở 150 dpi sai nhiều** (một lần sai 13 TB). Đọc dòng tên ở 400–800 dpi. Số CCCD lấy theo MRZ có mã kiểm tra. Tên trong MRZ không dấu, chỉ để đối chiếu.
2. **Excel không phải chuẩn dấu tên.** Ghép theo tên chủ trong Excel sai nhiều vì trùng tên.
3. **OSD xoay nhầm trang.** Luôn xem contact sheet toàn bộ trang trước khi dựng file.
4. **OCR số trong bảng sai:** mất dấu phẩy, nhầm 2/5, 8/0, 19,7/919,7. Mọi "lệch" trong 3 đợt đều do OCR. Đối chiếu Excel và đọc bằng mắt từng bảng.
5. **Phân loại trang sai:**
   - Trang danh sách thửa thứ 2 (bảng tiếp, không có tiêu đề) hay bị xếp '?'.
   - Trang danh sách bị xếp nhầm là thẻ.
   - Cách xử lý: chạy `read_table` trên mọi trang '?' và gắn trang có dòng bảng vào bộ.
6. **Ảnh chụp điện thoại nghiêng, mờ:** chống nghiêng theo đường kẻ ngang. Cột 15a khớp theo mẫu tỉ lệ. Trang quá mờ thì đo tay.
7. **Thẻ chụp ngang, ngược, nhòe:** thử đủ 4 hướng. Mã kiểm tra MRZ quyết định số. Thẻ nhòe hẳn thì báo chụp lại.
8. **Mục 1b có chuỗi chấm dài:** phải tìm đúng cuối chữ "CCCD:" (theo nét cao) để số không đè chữ hoặc lệch xa.
9. **Danh sách thửa đổi làm số trang TBXN đổi** (ví dụ 2414 từ 3 trang xuống 2 trang): tính lại toàn bộ bảng ghim và file gộp, không vá từng chỗ.
10. **Đổi hoặc xoá số TB:** sinh lại docx/pdf, tên file, file gộp, bookmark, xlsx. Chuyển file cũ sang thư mục riêng, không gửi nhầm.
11. **File gộp quá nặng** do ảnh màu điện thoại: chuyển A4 thang xám 150 dpi, JPEG chất lượng 68 (198 MB → 97 MB).
12. **Script chạy song song dùng chung file tạm** sẽ ghi đè nhau: đặt tên file tạm riêng theo trang. Không chạy `rm -rf` với glob tương đối (bị chặn); tạo thư mục mới.
13. **Một thẻ nằm ở nhiều bộ** (một chủ 2 đơn, vợ/chồng, chụp nhầm thẻ chủ đơn khác): luôn liệt kê thẻ trùng giữa các bộ.
14. **Cùng một hồ sơ nằm ở 2 file hoặc 2 TDP** (TB 2667 "lấy tạm Trung Xuân" chính là bộ 24 của file Trung Xuân): kiểm tra trùng (tờ, thửa, chủ) giữa mọi file trước khi cấp số.
15. **Người ký đơn có thể khác chủ đơn in, tên in có thể bị gạch** và ghi tay "(đã mất) …": đọc cả dòng 1a và chữ ký.
16. **Người dùng đổi quy tắc** (ghi tay → CCCD; xoá dòng gạch → giữ dòng gạch): áp dụng lại cho toàn bộ hồ sơ đã làm, kiểm lại, giao lại đủ bộ file.

---

## Phụ lục C. Script OCR, phân loại, montage, đọc danh sách (chép từ Việt Yên Phụ lục A)

### [VY] Phụ lục A. Script cho Quy trình GHÉP và KIỂM TRA (OCR, phân loại, montage, đọc danh sách, chia tên dài)

Lấy từ skill `ho-so-quet-dat-dai-viet-yen`, đã chạy thực tế ở các bộ 1608–1766, 1954–2073 và 2354–2467.
- Viết cho sandbox claude.ai: ở phiên mới copy vào `/home/claude/tools/`. Trên máy Windows dùng `python` thay `python3`, đổi các đường dẫn `/home/claude/…`, `/mnt/user-data/…` cho phù hợp.
- `classify.py` đã đổi sang mã loại trang thống nhất (mục 2.4). Các phần khác giữ nguyên bản gốc.

Cài đặt: `apt` có sẵn `tesseract-ocr` + `tesseract-ocr-vie`, `poppler-utils` (pdftoppm); `pip install --break-system-packages pytesseract pypdf img2pdf openpyxl opencv-python-headless pillow`. Font tiếng Việt: `/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf`.

Lệnh nền mẫu:
```bash
# render + OCR tất cả trang của từng đơn
while IFS=$'\t' read so f; do mkdir -p d/$so; pdftoppm -r 100 -gray "$f" d/$so/p; done < render.lst
ls d/*/p-*.pgm | xargs -P8 -n4 python3 tools/ocr_page.py 2> ocr.err; touch done.flag
# phân loại
for s in $(ls d); do python3 tools/classify.py d/$s d/$s/cls.json; done
```

#### [VY] ocr_page.py: Xoay trang đúng chiều (OSD → thử 4 chiều), lưu *.u.png / *.txt / *.rot
```python
#!/usr/bin/env python3
"""OCR one page image: detect rotation, save upright PNG (*.u.png) and text (*.txt) + rotation (*.rot)."""
import re, subprocess, sys
from pathlib import Path
from PIL import Image
import pytesseract

KW = re.compile(r"đất|của|và|Họ|tên|số|thửa|năm|ngày|người|dụng|ĐĂNG|DANH|SÁCH", re.I)


def ocr(im):
    try:
        return pytesseract.image_to_string(im, lang="vie", config="--psm 6")
    except Exception:
        return ""


def main(path):
    p = Path(path)
    out_png = p.with_suffix(".u.png")
    if p.with_suffix(".txt").exists():
        return
    im = Image.open(p).convert("L")
    rot = None
    try:
        osd = pytesseract.image_to_osd(im, config="--psm 0 -c min_characters_to_try=5")
        m = re.search(r"Rotate: (\d+)", osd)
        c = re.search(r"Orientation confidence: ([\d.]+)", osd)
        if m and c and float(c.group(1)) > 1.5:
            rot = int(m.group(1))
    except Exception:
        pass
    best = None
    if rot is not None:
        u = im.rotate(-rot, expand=True)
        t = ocr(u)
        best = (len(KW.findall(t)), rot, u, t)
    if best is None or best[0] < 8:
        for r in (0, 90, 270, 180):
            if best is not None and r == best[1]:
                continue
            u = im.rotate(-r, expand=True)
            t = ocr(u)
            n = len(KW.findall(t))
            if best is None or n > best[0]:
                best = (n, r, u, t)
            if n > 15:
                break
    n, r, u, t = best
    u.save(out_png)
    p.with_suffix(".rot").write_text(f"{r} {n}\n")
    p.with_suffix(".txt").write_text(t, encoding="utf-8")


if __name__ == "__main__":
    for a in sys.argv[1:]:
        try:
            main(a)
        except Exception as e:
            print("ERR", a, e, file=sys.stderr)
```

#### [VY] classify.py: Phân loại trang D/K/5/C/T/? theo từ khóa
(Bản gốc trả mã cũ D/L/C/T/c/.; đã đổi sang mã thống nhất ở mục 2.4: L→K, C→5, c→C, .→?. Chỉ đổi giá trị trả về, từ khóa giữ nguyên.)
```python
import re, sys, json, unicodedata
from pathlib import Path
def cls(t):
    t = unicodedata.normalize("NFC", t)
    u = t.upper()
    if re.search(r"ĐƠN ĐĂNG|ĐĂNG K[ÝY] ĐẤT ĐAI\s*$|Kính gửi", t, re.M | re.I) and not re.search(r"THÔNG BÁO KẾT QUẢ", u):
        if re.search(r"DANH SÁCH", u) and not re.search(r"ĐƠN ĐĂNG", u):
            pass
        else:
            return "D"
    if re.search(r"THÔNG BÁO KẾT QUẢ", u): return "T"
    if re.search(r"SỬ DỤNG CHUNG THỬA|NHỮNG NGƯỜI SỬ DỤNG|Mẫu số 15a|15a", t, re.I): return "5"
    if re.search(r"DANH SÁCH CÁC THỬA|CÁC THỬA ĐẤT CỦA|Thửa đất số \(|Tờ bản đồ", t, re.I): return "K"
    if re.search(r"CĂN CƯỚC|IDVNM|CITIZEN|IDENTITY|Có giá trị|Quê quán|Nơi thường trú|Đặc điểm nhân dạng", t, re.I): return "C"
    return "?"
d = Path(sys.argv[1])
out = []
for f in sorted(d.glob("p-*.txt")):
    t = f.read_text(encoding="utf-8")
    rot = f.with_suffix(".rot").read_text().split()
    out.append({"p": int(f.stem[2:]), "cls": cls(t), "rot": int(rot[0]), "kw": int(rot[1])})
json.dump(out, open(sys.argv[2], "w"))
s = "".join(o["cls"] for o in out)
for i in range(0, len(s), 50): print(f"{i+1:4d} {s[i:i+50]}")
print("D count:", s.count("D"))
```

#### [VY] card_ocr2.py: Đọc số CCCD + tên từ vùng MRZ của ảnh thẻ (4 chiều)
```python
import sys, re, json, subprocess, os
from pathlib import Path
from PIL import Image
import pytesseract
# usage: card_ocr2.py outdir key pdf page [page...]
outdir, key, pdf = sys.argv[1], sys.argv[2], sys.argv[3]
for p in map(int, sys.argv[4:]):
    out = Path(outdir) / f"{key}_{p:03d}.json"
    if out.exists(): continue
    base = str(Path(outdir) / f"tmp_{key}_{p}")
    subprocess.run(["pdftoppm", "-r", "220", "-gray", "-f", str(p), "-l", str(p), "-singlefile", pdf, base], check=True)
    im = Image.open(base + ".pgm"); os.remove(base + ".pgm")
    ids, names = set(), set()
    for rot in (0, 90, 180, 270):
        r = im.rotate(-rot, expand=True)
        try: t = pytesseract.image_to_string(r, lang="eng", config="--psm 11")
        except Exception: continue
        tt = t.replace(" ", "")
        ids.update(re.findall(r"IDVNM\d{10}(\d{12})", tt)); ids.update(re.findall(r"(?<!\d)(0\d{11})(?!\d)", tt))
        names.update("<<".join(m) for m in re.findall(r"([A-Z]{2,})<<([A-Z<]{3,})", tt))
    out.write_text(json.dumps({"ids": sorted(ids), "names": sorted(names)[:4]}))
```

#### [VY] montage.py: Ghép các vùng crop có nhãn thành ảnh để đọc bằng mắt
```python
#!/usr/bin/env python3
"""montage.py spec.json out_prefix per_sheet cols
spec: [{"img": path, "box": [x0,y0,x1,y1] (fractions), "label": str, "scale": float}]"""
import json, sys
from PIL import Image, ImageDraw, ImageFont

spec = json.load(open(sys.argv[1]))
pref, per, cols = sys.argv[2], int(sys.argv[3]), int(sys.argv[4])
font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 18)
for s0 in range(0, len(spec), per):
    items = []
    for it in spec[s0:s0 + per]:
        im = Image.open(it["img"]).convert("L")
        W, H = im.size
        x0, y0, x1, y1 = it["box"]
        c = im.crop((int(x0 * W), int(y0 * H), int(x1 * W), int(y1 * H)))
        sc = it.get("scale", 0.6)
        c = c.resize((int(c.width * sc), int(c.height * sc)), Image.LANCZOS)
        items.append((it["label"], c))
    cw = max(c.width for _, c in items) + 10
    lines = max(l.count("\n") + 1 for l, _ in items)
    ch = max(c.height for _, c in items) + 24 * lines + 10
    rows = (len(items) + cols - 1) // cols
    sheet = Image.new("L", (cols * cw, rows * ch), 255)
    d = ImageDraw.Draw(sheet)
    for i, (lab, c) in enumerate(items):
        x, y = (i % cols) * cw, (i // cols) * ch
        d.multiline_text((x + 5, y + 2), lab, fill=0, font=font)
        sheet.paste(c, (x + 5, y + 24 * lines + 4))
        d.rectangle((x + 2, y, x + cw - 3, y + ch - 3), outline=0)
    sheet.save(f"{pref}_{s0 // per + 1:02d}.jpg", quality=85)
    print(f"{pref}_{s0 // per + 1:02d}.jpg", sheet.size)
```

#### [VY] ds_words.py: Đọc thô STT/Thửa/Tờ của danh sách thửa TBXN bằng word-box (lọc tờ 2 cấp trong dải)
```python
#!/usr/bin/env python3
"""Read STT / Thửa / Tờ triples from a 'Danh sách các thửa đất' page using word boxes.
Usage: ds_words.py out.json img...   (images upright)
"""
import json, re, sys
from pathlib import Path
import pytesseract
from PIL import Image

TO_MIN, TO_MAX = 150, 260  # tờ 2 cấp Tĩnh Lai (3 cấp + 155) – chỉ để nhận dạng cột


def words(im):
    out = []
    for psm in (6, 11, 4):
        d = pytesseract.image_to_data(im, lang="vie", config=f"--psm {psm}", output_type=pytesseract.Output.DICT)
        for t, x, y, w, h, c in zip(d["text"], d["left"], d["top"], d["width"], d["height"], d["conf"]):
            s = t.strip().strip(".,;:|()[]'\"_-")
            if re.fullmatch(r"\d{1,4}", s) and h > 8:
                cx, cy = x + w / 2, y + h / 2
                if any(abs(o["x"] - cx) < 12 and abs(o["y"] - cy) < 12 for o in out):
                    continue
                out.append({"v": s, "x": cx, "y": cy, "h": h, "c": float(c), "psm": psm})
    return out


def process(path):
    im = Image.open(path).convert("L")
    sc = 1.0
    im = im.resize((int(im.width * sc), int(im.height * sc)), Image.LANCZOS)
    W = im.width
    ws = [w for w in words(im) if w["x"] < 0.55 * W]
    # tờ candidates
    to_c = [w for w in ws if len(w["v"]) == 3 and TO_MIN <= int(w["v"]) <= TO_MAX]
    if not to_c:
        return {"rows": [], "n_words": len(ws)}
    # column x of tờ = median x of candidates that have >=2 digit tokens to their left on same line
    rows = []
    used = set()
    for t in sorted(to_c, key=lambda w: w["y"]):
        left = [w for w in ws if w is not t and w["x"] < t["x"] - 40 and abs(w["y"] - t["y"]) < 0.9 * t["h"] + 10]
        left.sort(key=lambda w: -w["x"])
        if not left:
            continue
        thua = left[0]
        stt = left[1] if len(left) > 1 else None
        key = (round(t["y"]), round(t["x"]))
        if key in used:
            continue
        used.add(key)
        rows.append({"stt": stt["v"] if stt else "", "thua": thua["v"], "to": t["v"], "y": round(t["y"]),
                     "x_to": round(t["x"]), "x_thua": round(thua["x"]), "conf": [stt["c"] if stt else -1, thua["c"], t["c"]]})
    # keep the tờ column: x_to close to the median
    if rows:
        xs = sorted(r["x_to"] for r in rows)
        med = xs[len(xs) // 2]
        rows = [r for r in rows if abs(r["x_to"] - med) < 0.08 * W]
        # thửa column must be left of tờ by a stable gap
        gaps = sorted(r["x_to"] - r["x_thua"] for r in rows)
        gm = gaps[len(gaps) // 2]
        rows = [r for r in rows if abs((r["x_to"] - r["x_thua"]) - gm) < 0.06 * W]
    return {"rows": rows, "n_words": len(ws)}


if __name__ == "__main__":
    out = {}
    for a in sys.argv[2:]:
        try:
            out[Path(a).stem] = process(a)
        except Exception as e:
            out[Path(a).stem] = {"err": str(e)}
    json.dump(out, open(sys.argv[1], "w"), ensure_ascii=False)
```

#### [VY] unline.py: Xóa đường kẻ bảng trước khi OCR
```python
import cv2, numpy as np
from PIL import Image
def unline(pil, scale=2):
    g = np.array(pil.convert("L"))
    g = cv2.resize(g, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    th = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 15)
    H, W = th.shape
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, W // 30), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(30, H // 40)))
    lines = cv2.morphologyEx(th, cv2.MORPH_OPEN, hk) | cv2.morphologyEx(th, cv2.MORPH_OPEN, vk)
    lines = cv2.dilate(lines, np.ones((3, 3), np.uint8))
    clean = th & ~lines
    return Image.fromarray(255 - clean)
```

#### [VY] p1_loc.py: Render trang 1 đơn 150 dpi và lấy toạ độ từng dòng (tìm dòng Họ tên / CCCD / mục 2)
```python
#!/usr/bin/env python3
"""Render đơn page 1 at 150 dpi (upright) and locate name/CCCD/section-2 lines. Usage: p1_loc.py so ..."""
import json, re, subprocess, sys, os, unicodedata
from PIL import Image
import pytesseract
T3 = "/home/claude/t3"
don = json.load(open(f"{T3}/don.json")); types = json.load(open(f"{T3}/types.json"))
for so in sys.argv[1:]:
    outp = f"{T3}/p1/{so}.json"
    if os.path.exists(outp): continue
    p = types[so].find("D") + 1
    rot = int(open(f"{T3}/d/{so}/p-{p}.rot").read().split()[0])
    base = f"{T3}/p1/{so}"
    subprocess.run(["pdftoppm", "-r", "150", "-gray", "-f", str(p), "-l", str(p), "-singlefile", don[so]["file"], base], check=True)
    im = Image.open(base + ".pgm").rotate(-rot, expand=True, fillcolor=255); im.save(base + ".png"); os.remove(base + ".pgm")
    d = pytesseract.image_to_data(im, lang="vie", config="--psm 6", output_type=pytesseract.Output.DICT)
    lines = {}
    for i, t in enumerate(d["text"]):
        if not t.strip(): continue
        k = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
        L = lines.setdefault(k, {"t": [], "y0": 1e9, "y1": 0})
        L["t"].append(t); L["y0"] = min(L["y0"], d["top"][i]); L["y1"] = max(L["y1"], d["top"][i] + d["height"][i])
    res = {"p": p, "W": im.width, "H": im.height, "lines": []}
    for k, L in sorted(lines.items(), key=lambda kv: kv[1]["y0"]):
        res["lines"].append([L["y0"], L["y1"], unicodedata.normalize("NFC", " ".join(L["t"]))])
    json.dump(res, open(outp, "w"), ensure_ascii=False)
```

#### [VY] split_long.py: Chia tên file quá dài thành k cặp TBXN+DDK và cập nhật Excel
```python
#!/usr/bin/env python3
"""Chia tên file dài theo skill: tăng k = 2, 3… chia danh sách thửa thành k phần liên tiếp (gần bằng nhau, giữ thứ tự)
đến khi mọi 'KH 2959.07777.<chuỗi>.TBXN.pdf' ≤ LIM; mỗi phần một cặp TBXN + DDK (sao chép nguyên nội dung).
Usage: split_long.py SRC_ROOT DST_ROOT LIM report.json"""
import json, re, shutil, sys
from pathlib import Path
from openpyxl import load_workbook

src, dst, LIM, rep = Path(sys.argv[1]), Path(sys.argv[2]), int(sys.argv[3]), sys.argv[4]
if dst.exists():
    shutil.rmtree(dst)
shutil.copytree(src, dst)
PRE, SUF = "KH 2959.07777.", ".TBXN.pdf"


def chunks(lst, k):
    n = len(lst); out = []; i = 0
    for j in range(k):
        size = n // k + (1 if j < n % k else 0)
        out.append(lst[i:i + size]); i += size
    return out


done = {}
for d in sorted(dst.glob("TB *")):
    t = list(d.glob("*.TBXN.pdf")); dd = list(d.glob("*.DDK.pdf"))
    assert len(t) == 1 and len(dd) == 1, d
    t, dd = t[0], dd[0]
    if len(t.name) <= LIM:
        continue
    items = re.match(r"KH 2959\.07777\.(.+)\.TBXN\.pdf", t.name).group(1).split("-")
    k = 2
    while True:
        parts = chunks(items, k)
        names = [PRE + "-".join(p) for p in parts]
        if all(len(n + SUF) <= LIM for n in names):
            break
        k += 1
    for n in names:
        shutil.copyfile(t, d / (n + ".TBXN.pdf"))
        shutil.copyfile(dd, d / (n + ".DDK.pdf"))
    t.unlink(); dd.unlink()
    done[d.name] = {"k": k, "goc": len(t.name), "names": [n + ".TBXN.pdf" for n in names],
                    "max": max(len(n + SUF) for n in names), "so_thua": [len(p) for p in parts]}

# cập nhật Excel
xl = next(dst.glob("BANG_DOI_CHIEU_*.xlsx"))
wb = load_workbook(xl); ws = wb.worksheets[0]
hdr = [c.value for c in ws[1]]
ci = {h: i for i, h in enumerate(hdr)}
for row in ws.iter_rows(min_row=2):
    key = f"TB {row[0].value}"
    if key in done:
        info = done[key]
        row[ci["Tên file TBXN"]].value = "\n".join(info["names"])
        row[ci["Tên file DDK"]].value = "\n".join(n.replace(".TBXN.pdf", ".DDK.pdf") for n in info["names"])
        row[ci["Độ dài tên TBXN"]].value = info["max"]
        note = f"Tên gốc {info['goc']} ký tự > {LIM}: chia {info['k']} cặp TBXN+DDK ({'+'.join(map(str, info['so_thua']))} thửa), nội dung PDF giữ nguyên"
        old = row[ci["Ghi chú"]].value
        row[ci["Ghi chú"]].value = f"{old}; {note}" if old else note
wb.save(xl)
json.dump(done, open(rep, "w"), ensure_ascii=False, indent=1)
for k, v in done.items():
    print(k, f"gốc {v['goc']} → {v['k']} cặp, dài nhất {v['max']}, số thửa {v['so_thua']}")
print("tên dài nhất toàn bộ:", max(len(f.name) for f in dst.rglob("*.pdf")))
```

#### [VY] Đoạn mẫu: tìm chữ viết tay dưới bảng danh sách thửa
```python
import numpy as np; from PIL import Image
im = Image.open(f'd/{so}/p-{p}.u.png').convert('L'); a = np.array(im) < 120
rows = np.where(a.sum(1) > im.width * 0.3)[0]          # các đường kẻ ngang dài
y1 = rows[-1]; W = im.width
ink = a[y1 + 8:y1 + 260, int(.03 * W):int(.58 * W)].sum()  # > ~3000 là có chữ viết tay → crop xem bằng mắt
```
#### [VY] Đoạn mẫu: dải họ tên + CCCD để đọc bằng mắt
Từ `p1_loc.py` lấy dòng khớp `H[ọộoô] v[àa] t[êe]n` và `Gi[ấâa]y t[ờơo]|nh[âa]n th[âa]n|CCCD`; crop từ (dòng tên − 25 px) đến (dòng CCCD + 25 px), 6–97 % chiều rộng; ghép 16 đơn/ảnh, ghi nhãn 3 số cuối. Kết quả đọc ghi vào `eye_id.txt` dạng `so|tên in|sửa tay|CCCD|ghi chú`.

---

## Phụ lục D. Quy trình làm TBXN B0–B11 và mã nguồn (chép từ Việt Yên mục 4 và Phụ lục B)

### [VY] 4. Quy trình TBXN: làm TBXN mới, điền CCCD, gộp in (bước B0–B11)

**B0. Hỏi một lần trước khi làm**, gom các câu sau:
- Ngày ghi trên TBXN.
- Thời điểm đăng ký của đợt (mẫu đang ghi "tháng 11 năm 2026").
- File Excel đối chiếu.
- Dải số TB và cách đánh số.
- Mẫu docx.
- Có cần điền CCCD vào đơn/15a không.
- Đầu ra mong muốn.

Không có Excel thì không làm được TBXN (không đổi được số tờ/thửa). Việc đã có quy tắc rõ thì làm luôn, không hỏi.

**B1. Lấy file**
- Copy sang thư mục làm việc. Không sửa file gốc.
- So md5 với bản cũ (nếu có).

**B2. Render, xoay thẳng, phân loại, tách bộ** (Phụ lục B.1)
- Render: `pdftoppm -r 150 -gray -png`.
- Mã loại trang D/K/5/C/? (mục 2.4). Tách bộ: mỗi bộ bắt đầu ở một trang D.
- Làm contact sheet khoảng 10×6 trang mỗi ảnh, ghi tên file gốc, số trang và loại trang dưới mỗi ô. Xem bằng mắt TOÀN BỘ.
- Sửa phân loại sai: trang danh sách thửa thứ 2 hay bị xếp '?', nên chạy dò bảng trên mọi trang '?'.
- Trang đơn lộn ngược làm OCR không ra D: neo theo trang 15a. Giữa hai trang 15a liên tiếp mà không có D thì D là trang ngay trước trang K đầu tiên, hoặc ngay trước trang 5.
- In chuỗi mã trang (ví dụ `D K K 5 C | D 5 C ?`) để rà nhanh. Đối chiếu số bộ tách được với số đơn ghi trên tên file (ví dụ "80 đơn").
- Phát hiện trang sai sau khi đã dựng file: dựng lại toàn bộ PDF từ ảnh trang đã thẳng, không vá từng trang.
- Giữ bảng ánh xạ trang ↔ bộ ↔ file gốc.

**B3. Đọc thẻ** (Phụ lục B.2)
- Đọc MRZ ở 300 dpi, lấy số CCCD và ngày sinh có mã kiểm tra.
- Cắt từng thẻ, đọc mặt trước.
- Dựng ảnh soát: mặt trước thẻ kèm tên in trên đơn. Đọc bằng mắt từng bộ.
- Ghi file `cards_read.txt` theo dạng `bộ|tên theo thẻ|số|ngày sinh|ghi chú`.
- Dấu tên: phóng to dòng tên lên 400–800 dpi. OCR hay sai dấu chữ viết tay (Xuyên → Xuyến); không chắc thì hỏi.

**B4. Đọc mục 1 của đơn**
- Tên (1a), CCCD (1b), "Tổng số thửa đất" (OCR `--psm 4`).
- Chữ ký: người ký có thể khác chủ đơn.

**B5. Đọc thửa** (Phụ lục B.3)
- OCR bảng rồi ghép với Excel.
- Dựng ảnh soát: ảnh bảng bên trái; bên phải ghi giá trị OCR, giá trị Excel và số 2 cấp.
- Đọc bằng mắt, ghi danh sách theo dạng `bộ: thửa/tờ; …`, đánh dấu `gach`, `x`, `suy`.
- Cách nhanh khi chỉ cần số thửa/tờ: cắt khoảng 36% bề rộng bên trái trang K (cột STT, thửa, tờ), ghép khoảng 6 bộ mỗi ảnh, có nhãn file và trang.
- Số dòng lệch "Tổng số thửa": mở ảnh mọi trang của bộ. Thường do trang 2 tờ kê khai bị lộn ngược hoặc bị xếp '?' (ví dụ một hồ sơ: thửa thứ 10 là 325/24, nằm trên trang lộn ngược).
- Đơn 1 thửa: đọc dòng "Thửa đất số …; Tờ bản đồ số …", diện tích, mục đích.
- Kiểm tra:
  - Số dòng bằng Tổng số thửa.
  - Không trùng thửa giữa các bộ (và với các bộ đã làm ở Phụ lục D).
  - Mọi thửa có trong Excel.

**B6. Báo các trường hợp tồn**
- Nhóm theo loại: A. Dấu tên; B. Thửa ngoài Excel; C. Thẻ khác chủ / thiếu thẻ; D. Trùng / thiếu / viết tay.
- Mỗi mục ghi: số TB hoặc bộ, tên, file gốc và trang, đề xuất.
- Để người dùng trả lời gọn kiểu "A1 đúng, B2 bỏ".

**B7. Sinh TBXN** (Phụ lục B.5)
- Chuyển PDF: `soffice --headless --convert-to pdf`.
- Kiểm bằng `pdftotext` (Phụ lục B.7), rồi xem ảnh vài file.

**B8. Điền CCCD vào 1b và 15a** (Phụ lục B.6, quy tắc mục 3.8), nếu người dùng yêu cầu.
- Dựng ảnh soát các ô đã điền, xem bằng mắt.

**B9. Gộp và đóng gói** (Phụ lục B.8)
- **File "TBXN kèm đơn":**
  - Theo thứ tự số TB. Mỗi bộ gồm: TBXN → đơn → danh sách thửa → 15a → CCCD (giữ thứ tự trang gốc).
  - Bookmark `TB n - TÊN (TDP)`.
  - A4, trang thẳng, 150 dpi, thang xám. Ảnh màu chụp điện thoại đổi sang JPEG xám chất lượng 68 (đã giảm 198 MB xuống 97 MB).
- **Các file khác:**
  - TBXN gộp (chỉ có TBXN).
  - ZIP gồm thư mục `Word/` và `PDF/`.
  - Bản màu các trang 15a đã điền.
  - Bản scan đã chuẩn hoá của các hồ sơ đã làm (1 PDF), nếu người dùng cần.
  - Hồ sơ dư hoặc bị bỏ, kèm lý do (sheet "Ho so bo").
- **Bảng rà soát .xlsx:**
  - Định dạng: Arial 10, kẻ viền, cố định dòng đầu, có bộ lọc, tô vàng dòng cần xem.
  - Sheet "Ra soat", các cột: Số TB | TDP | Bộ | Trang gốc | Họ tên theo thẻ | CCCD | Tên in trên đơn | Tổng thửa trên đơn | Số thửa đã lập | Tờ/thửa trên đơn | Tờ/thửa 2 cấp | Chung/riêng | Thửa gạch/x | Trang trong file kèm đơn | Tên file | Ghi chú.
  - Các sheet khác (tuỳ việc): "Thua", "Dien tich - muc dich", "Mau 15a", "Nguoi khac tren don", "Can xem lai", "Ghim in" (từ trang – đến trang, số trang TBXN, số trang đơn), "Trang file TBXN", "Ho so bo".

**B10. Kiểm tra cuối**
- Số TB liên tục, đúng dải, đúng số lượng từng TDP.
- PDF có đủ tên, CCCD, ngày, tổng thửa, diện tích.
- Contact sheet file gộp (khung đánh dấu trang đầu mỗi TB): không có trang ngược, không lệch khổ.
- Bookmark đủ.
- Bảng ghim tính lại sau MỌI thay đổi số trang.

**B11. Giao file**
- Gửi file và báo ngắn: đã làm gì, số liệu chính, danh sách cần xem lại (nhóm theo loại, kèm số TB).
- Không kể lại các bước.

### [VY] Phụ lục B. Mã nguồn cho Quy trình TBXN (xoay thẳng, đọc thẻ, đọc thửa, sinh docx, điền CCCD, gộp in)

Lấy từ skill `tbxn-ho-so-dat-dai`, đã chạy thực tế ở các đợt 2354–2466 và 2469–2629. Mã loại trang D/K/5/C/? (mục 2.4).

- **Công cụ:** poppler (`pdftoppm`, `pdftotext`, `pdfimages`), tesseract + gói `vie`, opencv-python, pytesseract, Pillow, numpy, img2pdf, pypdf, python-docx, openpyxl, LibreOffice.
- **Chạy song song:** tối đa 2 tiến trình. Mỗi tiến trình dùng file tạm riêng theo trang.

#### [VY] B.1 Xoay thẳng, phân loại trang, tách bộ

```python
import re, json, subprocess, unicodedata
import pytesseract
from PIL import Image

def strip(s):  # bỏ dấu để so khớp chịu lỗi OCR
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    return s.replace('đ', 'd').replace('Đ', 'D').upper()

KW = re.compile(r"DAT|CUA|VA|HO|TEN|SO|THUA|NAM|NGAY|NGUOI|DUNG|DANG")

def classify(t):
    s = strip(t)
    if re.search(r"DON DANG K[YI]|DANG KY DAT DAI|DANG KI DAT DAI|KINH GUI", s): return 'D'
    if re.search(r"DANH SACH CAC THUA|CAC THUA DAT|THUA DAT CUA MOT", s): return 'K'
    if re.search(r"15A|DANH SACH NHUNG NGUOI|NGUOI SU DUNG CHUNG|SU DUNG CHUNG|SO HUU CHUNG", s): return '5'
    if re.search(r"CAN CUOC|CONG DAN|IDVNM|SOCIALIST|IDENTITY|QUOC TICH|NOI THUONG TRU|NOI CU TRU", s): return 'C'
    return '?'

def osd(png):
    out = subprocess.run(['tesseract', png, '-', '--psm', '0'], capture_output=True, text=True).stdout
    m = re.search(r'Rotate: (\d+)', out)
    return int(m.group(1)) if m else 0

def upright(png):
    """Thử góc OSD trước rồi 0/180/90/270; chọn góc có nhiều từ khoá nhất ở nửa trên trang."""
    im = Image.open(png).convert('L')
    r0 = (360 - osd(png)) % 360
    best = None
    for rot in [r0] + [x for x in (0, 180, 90, 270) if x != r0]:
        r = im.rotate(rot, expand=True) if rot else im
        t = pytesseract.image_to_string(r.crop((0, 0, r.width, r.height // 2)), lang='vie', config='--psm 6')
        sc = len(KW.findall(strip(t)))
        if best is None or sc > best[0]:
            best = (sc, rot, t)
        if sc > 15:
            break
    sc, rot, t = best
    return (im.rotate(rot, expand=True) if rot else im), rot, classify(t)

# Tách bộ: mỗi bộ bắt đầu ở trang D (trang đầu file phải là D, nếu không thì xem tay)
def bundles(classes):
    bo, cur = [], None
    for p, c in enumerate(classes, 1):
        if c == 'D':
            cur = {'k': len(bo) + 1, 'pages': []}; bo.append(cur)
        cur['pages'].append(p)
    for b in bo:
        b['seq'] = ' '.join(classes[p - 1] for p in b['pages'])
    return bo
```

**Lưu ý:**
- OSD/keyword có thể xoay nhầm (ví dụ trang CCCD vốn đã thẳng). Luôn xem contact sheet.
- Chỉ chuẩn hoá scan (không cần phân loại trang) thì có thể chỉ dùng OSD và đọc thêm `Orientation confidence` trong kết quả; dưới 2.0 thì giữ nguyên trang và đánh dấu để xem bằng mắt.
- Khi dựng file gộp từ PDF đã chuẩn hoá thì lấy nguyên trang gốc, không xoay lại.

#### [VY] B.2 Đọc MRZ thẻ CCCD (số + ngày sinh, có mã kiểm tra)

```python
D = str.maketrans('OQDUIlSBZG', '0000115820')  # sửa lỗi OCR chữ -> số
WL = '-c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789<'

def chk(s):  # checksum ICAO 7-3-1
    t = 0
    for i, c in enumerate(s):
        v = int(c) if c.isdigit() else (0 if c == '<' else ord(c) - 55)
        t += v * (7, 3, 1)[i % 3]
    return t % 10

def parse_mrz(txt):
    out = []
    L = [re.sub(r'\s', '', l) for l in txt.split('\n')]
    L = [l for l in L if len(l) >= 15]
    for k, l in enumerate(L):
        m = re.search(r'D.?VNM([0-9A-Z]{9})([0-9A-Z])([0-9A-Z]{12})', l)  # IDVNM + 9 số cuối + check + 12 số
        if not m:
            continue
        a, c, full = [x.translate(D) for x in m.groups()]
        ok = a.isdigit() and c.isdigit() and chk(a) == int(c) and full.isdigit() and full[3:] == a
        dob = name = None
        for l2 in L[k + 1:k + 3]:
            mm = re.match(r'([0-9A-Z]{6})([0-9A-Z])[MF<]', l2)  # YYMMDD + check + giới tính
            if mm and dob is None:
                d, cd = mm.group(1).translate(D), mm.group(2).translate(D)
                if d.isdigit() and cd.isdigit() and chk(d) == int(cd):
                    dob = d
            elif '<<' in l2 and not re.search(r'\d{4}', l2):
                name = re.sub(r'<+', ' ', l2).strip()  # tên KHÔNG dấu, chỉ để đối chiếu
        out.append(dict(cccd=full, ok=ok, dob=dob, name=name))
    return out

# Dùng: pdftoppm -r 300 trang -> xoay thẳng -> thử 0/180/90/270:
#   parse_mrz(pytesseract.image_to_string(img, lang='eng', config='--psm 6 ' + WL))
```

**Lưu ý:**
- Chỉ nhận số có `ok=True`.
- Thẻ mặt trước mờ thì lấy số theo MRZ (checksum khớp).
- Không có MRZ (chỉ có mặt trước, thẻ mẫu mới) thì đọc số in ở mặt trước bằng mắt.

#### [VY] B.3 Dò và OCR bảng danh sách thửa (có chống nghiêng)

```python
import cv2, numpy as np

def lines(mask, axis, gap=12):
    idx = np.where(mask.sum(axis=axis) > 0)[0]; groups = []
    for i in idx:
        if groups and i - groups[-1][-1] <= gap: groups[-1].append(i)
        else: groups.append([i])
    return [int(np.mean(g)) for g in groups]

def ocr_cell(g, box, wl):
    x0, y0, x1, y1 = box
    c = g[y0 + 5:y1 - 4, x0 + 5:x1 - 4]
    if c.size == 0: return ''
    c = cv2.copyMakeBorder(c, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
    c = cv2.resize(c, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
    return pytesseract.image_to_string(c, config=f'--psm 7 -c tessedit_char_whitelist={wl}').strip()

def skew(g):  # góc nghiêng (độ) theo các đường kẻ ngang dài
    H, W = g.shape
    bw = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    hm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (W // 15, 1)))
    hm = cv2.dilate(hm, np.ones((3, 3), np.uint8))
    n, lab, st, _ = cv2.connectedComponentsWithStats(hm); angs = []
    for i in range(1, n):
        x, y, w, h, a = st[i]
        if w < W * 0.35: continue
        ys, xs = np.where(lab[y:y + h, x:x + w] == i)
        if len(xs) >= 50: angs.append(np.degrees(np.arctan(np.polyfit(xs, ys, 1)[0])))
    return float(np.median(angs)) if angs else 0.0

def deskew(g):
    a = skew(g)
    if abs(a) > 0.05:
        H, W = g.shape
        g = cv2.warpAffine(g, cv2.getRotationMatrix2D((W / 2, H / 2), a, 1.0), (W, H),
                           flags=cv2.INTER_CUBIC, borderValue=255)
    return g

def read_table(g):
    """Cột: [STT, thửa, tờ, địa chỉ, diện tích, mục đích, thời hạn, nguồn gốc]"""
    H, W = g.shape
    bw = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    hm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (W // 12, 1)))
    vm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, 18)))
    rows, ys = [], lines(hm, 1, gap=6)
    for y0, y1 in zip(ys, ys[1:]):
        if not 22 <= y1 - y0 <= 200: continue
        band = vm[y0 + 3:y1 - 3]
        if band.shape[0] < 5: continue
        cov = (band > 0).sum(axis=0) >= 0.75 * band.shape[0]
        xs = lines(cov.astype(np.uint8)[None, :], 0, gap=8)
        if len(xs) < 7: continue
        cols = list(zip(xs, xs[1:]))
        f = lambda k, wl: ocr_cell(g, (cols[k][0], y0, cols[k][1], y1), wl) if len(cols) > k else ''
        rows.append(dict(y=y0, y2=y1, stt=f(0, '0123456789'), thua=f(1, '0123456789'), to=f(2, '0123456789'),
                         dt=f(4, '0123456789,.'), md=f(5, 'ABCDEFGHIJKLMNOPQRSTUVWXYZ+,'), cx=xs))
    return rows
```

**Lưu ý:**
- Bỏ dòng đánh số cột "(1)(2)(3)…".
- KHÔNG tin số OCR. Luôn dựng ảnh soát rồi đọc bằng mắt.
- Ảnh soát phải cắt rộng xuống dưới bảng khoảng 2 dòng để không sót dòng cuối hay dòng viết tay.

#### [VY] B.4 Lưới Mẫu 15a (ảnh nghiêng, thiếu nét kẻ)

```python
import itertools
T15A = [0.0, 0.0562, 0.2501, 0.3555, 0.4679, 0.6241, 0.729, 0.874, 1.0]
# tỉ lệ 9 đường dọc: STT | Họ tên | Năm sinh | Loại giấy tờ | Số | ... (đo từ các trang 15a)

def runs(v, gap=4):
    idx = np.where(v)[0]
    if len(idx) == 0: return []
    out, s, prev = [], idx[0], idx[0]
    for i in idx[1:]:
        if i - prev > gap: out.append((s + prev) // 2); s = i
        prev = i
    out.append((s + prev) // 2); return out

def grid_15a(g):  # g: ảnh xám đã deskew
    H, W = g.shape
    bw = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    hm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (W // 12, 1)))
    ys = runs((hm > 0).sum(axis=1) > W * 0.30, gap=5)
    best = []  # chuỗi dài nhất các đường ngang cách đều = thân bảng
    for i in range(len(ys)):
        seq = [ys[i]]
        for j in range(i + 1, len(ys)):
            d = ys[j] - seq[-1]
            if len(seq) == 1:
                if 15 <= d <= 70: seq.append(ys[j])
            else:
                step = seq[1] - seq[0]
                if abs(d - step) <= max(5, step * 0.25): seq.append(ys[j])
                elif d > step * 1.3: break
        if len(seq) > len(best): best = seq
    if len(best) < 3: return best, []
    y0, y1 = best[0], best[-1]
    vm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(15, (y1 - y0) // 6))))
    xs = runs((vm[y0:y1] > 0).sum(axis=0) > 0.55 * (y1 - y0), gap=6)
    return best, xs  # best: các đường ngang thân bảng (dòng 1 = best[0]..best[1])

def fit_cols(xs, T=T15A, tol=9):
    """Khớp đường dọc dò được (thiếu/thừa) với mẫu tỉ lệ -> 9 vị trí cột (trang ngang 150 dpi)."""
    xs = sorted(xs); best = None
    for i, j in itertools.combinations(range(len(xs)), 2):
        for a, b in itertools.combinations(range(9), 2):
            s = (xs[j] - xs[i]) / (T[b] - T[a])
            if not 1300 < s < 1900: continue
            o = xs[i] - s * T[a]
            m = [(k, x) for x in xs for k in range(9) if abs(o + s * T[k] - x) <= tol]
            sc = len({k for k, _ in m})
            if best is None or sc > best[0]: best = (sc, m)
    if best is None: return None
    A = np.array([[1, T[k]] for k, _ in best[1]]); y = np.array([x for _, x in best[1]])
    o, s = np.linalg.lstsq(A, y, rcond=None)[0]
    return [int(round(o + s * t)) for t in T]
```

**Lưu ý:**
- Vẽ lưới đã khớp lên ảnh và xem bằng mắt trước khi điền.
- Trang mờ quá, không dò được: đo tay toạ độ dòng/cột bằng cực tiểu độ sáng trung bình theo hàng/cột.

#### [VY] B.5 Sinh TBXN từ mẫu (vị trí run)

```python
import copy, docx, unicodedata
from docx.shared import Cm

def set_runs(p, texts):
    for r, t in zip(p.runs, texts):
        if t is not None: r.text = t

def put(cell, txt):
    rs = cell.paragraphs[0].runs; rs[0].text = txt
    for r in rs[1:]: r.text = ''

def make_tbxn(R, mau1, mauN, ngay='19', outdir='.'):
    """R = {so, name, cccd, tdp, chung, parts:[{th2, to2, dt, md, dc}]}"""
    nm = unicodedata.normalize('NFC', R['name']); cc = R['cccd'] or '…'; parts = R['parts']
    fname = 'KH 2959.07777.' + '-'.join(f"{p['to2']}.{p['th2']}" for p in parts) + '.TBXN'
    if len(parts) == 1:
        d = docx.Document(mau1); P = d.paragraphs; p = parts[0]
        set_runs(P[4], [None, None, nm, ''])                    # 1a) Họ và tên
        set_runs(P[5], [None, cc])                              # 1b) CCCD
        set_runs(P[6], [None, ' ' + R['tdp'], None])            # 1c) Địa chỉ: Tổ dân phố …
        set_runs(P[8], [None] * 4 + [str(p['th2'])] + [None] * 5 + [str(p['to2'])])  # Thửa số; Tờ số
        P[9].runs[0].text = 'c) Địa chỉ: ' + p['dc'] + ' '     # 2c) địa chỉ thửa
        for r in P[9].runs[1:]: r.text = ''
        dt = p['dt']; ch, ri = (dt, '0') if R.get('chung') else ('0', dt)
        set_runs(P[10], [None, None, dt, None, None, ch, None, None, ri, None])  # diện tích; chung; riêng
        set_runs(P[11], [None, dt])                             # diện tích quản lý
    else:
        d = docx.Document(mauN); P = d.paragraphs
        set_runs(P[3], [None, nm, '']); set_runs(P[4], [None, cc])
        set_runs(P[5], [None, ' ' + R['tdp'], None])
        set_runs(P[7], [None, str(len(parts))])                 # Tổng số thửa đất
        t = d.tables[2]; tmpl = copy.deepcopy(t.rows[1]._tr)
        for row in list(t.rows)[1:]: t._tbl.remove(row._tr)
        for k, p in enumerate(parts, 1):
            t._tbl.append(copy.deepcopy(tmpl)); c = t.rows[-1].cells
            for i, v in enumerate([str(k), str(p['th2']), str(p['to2']), p['dc'], p['dt'], p['md']]):
                put(c[i], v)
    d.tables[0].rows[0].cells[0].paragraphs[1].runs[3].text = f"{R['so']}/"   # Số: n/TB-ĐKĐĐ
    pd = d.tables[0].rows[0].cells[1].paragraphs[3]                             # Việt Yên, ngày 11 tháng …
    for r in pd.runs:
        if r.text.strip() == '11':
            r.text = r.text.replace('11', ngay); break
    assert f'ngày {ngay}' in ' '.join(pd.text.split())
    s = d.sections[0]; s.top_margin = Cm(1.5); s.bottom_margin = Cm(1.2)
    out = f"{outdir}/{R['so']} - {fname}.docx"; d.save(out); return out
# Sau đó: soffice --headless --convert-to pdf --outdir pdf docx/*.docx
```

**Lưu ý:** hàm chỉ thay NGÀY ký. Đợt khác tháng hoặc năm thì tìm đoạn chứa "Thời điểm đăng ký" và đoạn ngày ký, in `[r.text for r in p.runs]` rồi sửa thêm tháng, năm.

#### [VY] B.6 Điền CCCD vào Mẫu 15a và mục 1b của đơn

```python
from PIL import ImageDraw, ImageFont
BLUE = (20, 40, 160)
FONT = '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf'

def nam_sinh(c): return ('19' if c[3] in '01' else '20') + c[4:6]

def fit_font(d, text, maxw, size=22):
    while size > 12:
        f = ImageFont.truetype(FONT, size)
        if d.textlength(text, font=f) <= maxw: return f
        size -= 1
    return ImageFont.truetype(FONT, 12)

def fill_15a(gray, cx, ly, people, start_row=0, check_ink=True):
    """gray: ảnh 15a đã deskew; cx: 9 cột (fit_cols); ly: đường ngang thân bảng; people: [(TÊN, CCCD)]"""
    g = np.asarray(gray)
    bw = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    im = Image.fromarray(g).convert('RGB'); d = ImageDraw.Draw(im); log = []
    for r, (nm, c) in enumerate(people, start_row):
        y0, y1 = ly[r], ly[r + 1]
        for col, text in ((1, nm), (2, nam_sinh(c)), (3, 'CCCD'), (4, c)):
            x0, x1 = cx[col], cx[col + 1]
            cell = bw[y0 + 5:y1 - 4, x0 + 6:x1 - 5]
            if check_ink and cell.size and (cell > 0).mean() > 0.015:
                continue  # dân đã viết -> giữ nguyên
            f = fit_font(d, text, x1 - x0 - 14)
            bb = d.textbbox((0, 0), text, font=f)
            d.text((x0 + 8, (y0 + y1) // 2 - (bb[1] + bb[3]) // 2), text, font=f, fill=BLUE)
            log.append((r + 1, col + 1, text))
    return im, log
# check_ink=False cho trang 15a đã soát bằng mắt là trống (vết bẩn scan làm tưởng ô có chữ)

def cccd_end(g, y0, y1, x0):
    """x kết thúc chữ 'CCCD:' trên dòng 1b, bỏ qua chuỗi chấm phía sau (chỉ tính nét cao)."""
    h = y1 - y0
    band = g[max(0, y0 - 3):y1 + 4, x0:min(g.shape[1], x0 + 1100)]
    _, bw = cv2.threshold(band, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU); bw = bw > 0
    ext = np.array([(np.where(bw[:, j])[0][-1] - np.where(bw[:, j])[0][0]) if bw[:, j].any() else 0
                    for j in range(bw.shape[1])])
    xs = np.where(ext >= 0.38 * h)[0]; end = xs[0]
    for a, c in zip(xs, xs[1:]):
        if c - a > 1.6 * h: break
        end = c
    return x0 + int(end)

def fill_1b(im_rgb, line, cccd):
    """line = {y0, y1, x0} của dòng 'b) Giấy tờ nhân thân/pháp nhân (3): CCCD:'
    (tìm bằng pytesseract.image_to_data(top 60% trang, lang='vie', '--psm 4'), gom từ theo
    block/par/line, dòng có 'GIAY TO'/'NHAN THAN'/'PHAP NHAN' sau khi strip)."""
    g = np.asarray(im_rgb.convert('L'))
    x = cccd_end(g, line['y0'], line['y1'], line['x0']) + 22
    d = ImageDraw.Draw(im_rgb); f = ImageFont.truetype(FONT, 27)
    bb = d.textbbox((0, 0), cccd, font=f)
    d.text((x, line['y1'] - bb[3] - 2), cccd, font=f, fill=BLUE)
```

**Lưu ý:**
- Bản in gộp: chuyển trang đã điền sang A4 thang xám.
- Bản màu: xuất riêng file "các trang đã điền".
- Làm ảnh soát (cắt dòng 1b, cắt các dòng 15a đã điền) và xem toàn bộ.

#### [VY] B.7 Kiểm TBXN PDF bằng văn bản

```python
from pypdf import PdfReader
t = ' '.join(' '.join(p.extract_text() for p in PdfReader(pdf).pages).split())
ok = [f"{so}/TB" in t.replace(' ', ''), 'ngày 19 tháng 11 năm 2026' in t, name in t, (cccd in t) if cccd else True]
# nhiều thửa: f'Tổng số thửa đất: {n}' in t và mọi diện tích có trong t
# 1 thửa: f'số:{th2}' và f'số:{to2}' có trong t.replace(' ', '')
# Đếm số trang từng PDF (1 thửa phải = 1 trang)
```

#### [VY] B.8 Chuẩn A4 và gộp PDF có bookmark

```python
import io, img2pdf
from pypdf import PdfReader, PdfWriter
A4P = (img2pdf.mm_to_pt(210), img2pdf.mm_to_pt(297))

def a4_gray(im):  # 150 dpi; lưu JPEG quality=68, dpi=(150,150)
    im = im.convert('L'); W, H = (1240, 1754) if im.height >= im.width else (1754, 1240)
    im.thumbnail((W, H), Image.LANCZOS); c = Image.new('L', (W, H), 255)
    c.paste(im, ((W - im.width) // 2, (H - im.height) // 2)); return c

def img_page(path):
    im = Image.open(path)
    lay = img2pdf.get_layout_fun(A4P if im.height >= im.width else A4P[::-1])
    return PdfReader(io.BytesIO(img2pdf.convert(path, layout_fun=lay))).pages[0]

w = PdfWriter(); pg = 0; pin = []
for r in recs:  # theo số TB
    tb = PdfReader(tbxn_pdf[r['so']]); tu = pg + 1
    for p in tb.pages: w.add_page(p)
    for p in r['pages']: w.add_page(src_pdf.pages[p - 1])  # hoặc img_page(jpg A4) nếu cần chuẩn hoá
    pg += len(tb.pages) + len(r['pages'])
    w.add_outline_item(f"TB {r['so']} - {r['name']} ({r['tdp']})", tu - 1)
    pin.append((r['so'], tu, pg, len(tb.pages), len(r['pages'])))  # -> bảng ghim
w.write(out_pdf)
```
