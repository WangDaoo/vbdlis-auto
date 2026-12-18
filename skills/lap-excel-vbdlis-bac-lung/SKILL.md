---
name: lap-excel-vbdlis-bac-lung
description: Lập Excel dữ liệu (dạng dài, sheet DuLieu) và thư mục scan (TB <số>/DDK.pdf + TBT <tờ>_<thửa>.pdf) cho app VBDLIS Auto từ nguồn xã Bắc Lũng — Excel tổng kiểu "BIEU 01" (mỗi dòng 1 thửa, 1 Số TB) kèm thư mục TB đã ký số và thư mục đơn scan, HOẶC thư mục hồ sơ chia theo chủ (mỗi chủ 1 thư mục có TBT <tờ>_<thửa>.pdf + DDK…pdf, không có Excel, ví dụ "Bắc Lũng(chưa làm)"). Dùng khi người dùng muốn "tạo/lập Excel cho app", "chạy như Việt Yên" (A→B→C), chuẩn bị đợt chạy mới cho Bắc Lũng, nhóm thửa thành hồ sơ theo chủ, loại các hồ sơ đã chạy, đọc file can-xem, hoặc chạy app (L1/L2…) với file vừa lập và xử lý lỗi lúc chạy thật.
---

# Lập Excel + thư mục scan cho app VBDLIS Auto – xã Bắc Lũng

Script: [scripts/lap_excel.py](scripts/lap_excel.py) và [scripts/dung_nguon_thu_muc.py](scripts/dung_nguon_thu_muc.py) (chỉ cần Python + `openpyxl` + `pymupdf`). Lập 01/12/2026, thử trên đợt **Nội đông 16.11.2026** (1087 thửa) và đợt **Bắc Lũng (chưa làm)** (238 thửa, đã chạy thật 2 hồ sơ qua A+B).

App chạy theo cách Việt Yên: **A** tiếp nhận → **B** chuyên viên 2 tác vụ → lãnh đạo ký → **C** chuyên viên 5 tác vụ.

- Nguồn Bắc Lũng **không có số biên nhận**. Excel do skill này lập để trống cột Số biên nhận và mỗi hồ sơ khóa bằng **Số TB** nhỏ nhất của hồ sơ.
- **VBDLIS cấp Số biên nhận (15 chữ số, ví dụ `7498120260023xx`) khi app bấm «⚠ Lưu hồ sơ» ở A.** App (np_lib ≥ 43) **tự ghi số đó vào cột Số biên nhận của file Excel** ngay lúc đó. B và 5 tác vụ ở C tìm hồ sơ theo số này.

Phân vai tài khoản và cách đặt tên ở bước Lưu kho của Bắc Lũng: xem skill `ho-so-dat-dai-bac-lung`. Skill này lo **dữ liệu đầu vào cho app** và **cách chạy app với dữ liệu đó** (mục 8).

Trả lời người dùng bằng tiếng Việt, ngắn, có số liệu.

---

## 1. Nguyên tắc bắt buộc

1. **Nguồn chỉ đọc.**
   - Chạy bằng `python -I`.
   - Script để ngoài thư mục dữ liệu.
   - `--out` là **thư mục mới** (chưa có hoặc rỗng) và không nằm trong thư mục nguồn; cả 2 script tự chặn.
   - Không sửa Excel, PDF hay file đã làm. Cần sửa Excel thì sửa **bản sao** rồi trỏ `--excel` vào bản sao.
2. **KHÔNG chạy lại A/B cho hồ sơ đã chạy.** Làm lại sẽ tạo hồ sơ trùng trên hệ thống nhà nước.
   - Mỗi đợt mới phải truyền **mọi** file đã chạy trước đó vào `--da-lam` (`du-lieu-*.xlsx` hoặc `danh-sach-*.csv`).
   - Các file đã chạy tới 01/12/2026:
     - `Downloads\chay tool Bac Lung 16-11\chay tool Bac Lung 16-11\du-lieu-Noi Dong 16-11-Phan-1.xlsx`;
     - `Downloads\chay tool Bac Lung dot 2\du-lieu-Noi Dong dot 2-Phan-1.xlsx`;
     - `D:\tmp\out_bl_cl\du-lieu-Noi Dong chua lam-Phan-1.xlsx` (TB 9356, 9628, đã có Số biên nhận). File này nằm trong `D:\tmp`: **chép về chỗ cố định** cạnh 2 file trên rồi dùng bản đó.
   - Không chắc một hồ sơ đã chạy chưa: hỏi người dùng, hoặc tra trên VBDLIS theo tên chủ và tờ/thửa. Không đoán.
3. **CCCD là dữ liệu cá nhân.**
   - Chỉ dùng trong hồ sơ.
   - Khi báo cáo, chỉ hiện 4 số cuối. Script đã che khi in ra màn hình; file CSV và XLSX vẫn có đủ số vì app cần.
   - Không đưa CCCD hay tên người ra ngoài máy.
4. **Không nhập hay ghi tài khoản, mật khẩu, mã OTP** (Thảo, Bình, lãnh đạo) vào file nào. Người dùng tự đăng nhập Chrome của từng luồng.
5. **Không tự quyết chỗ mập mờ.**
   - Mọi thứ không chắc đều vào `can-xem-<ten>.csv` (hoặc `loi-nguon.csv`), không lập hồ sơ.
   - Báo người dùng, để người dùng quyết rồi chạy lại.

---

## 2. Đầu vào

Có 2 dạng nguồn.

**Dạng 1 – Excel tổng + thư mục TB + thư mục đơn** (đợt Nội đông 16.11): dùng thẳng `lap_excel.py`.

**Dạng 2 – thư mục chia theo chủ, không có Excel** (đợt «Bắc Lũng (chưa làm)», `D:\Xã Bắc Lũng\HỖ TRỢ VẤN ĐỀ AI\Bắc Lũng(chưa làm)`):

```
Bắc Lũng(chưa làm)/
  <Họ tên chủ>[ (<4 số>)]/
    TBT <tờ>_<thửa>.pdf      ← TB từng thửa, đã ký số, có lớp chữ
    DDK <tờ>_<thửa>.pdf      ← đơn, đặt theo 1 thửa của đơn (có thể nhiều đơn)
    DDK.pdf                  ← hoặc 1 đơn không ghi thửa
```

Chạy `dung_nguon_thu_muc.py` trước (mục 3.2) để dựng Excel nguồn `BIEU 01` + thư mục `tb/` + `don/` đúng dạng 1, rồi mới chạy `lap_excel.py`.

| Tham số `lap_excel.py` | Nội dung | Đợt Nội đông 16.11 |
|---|---|---|
| `--excel` | Excel tổng: tự dò sheet và hàng tiêu đề trong 15 hàng đầu; dò cột theo tên đã bỏ dấu (xem `COT_NGUON`) | `…\15. Nhất - Nội đông - 16.11.2026 - Có dấu + chữ ký\Nội đông 1087 thửa 16.11.2026_signed.xlsx`, sheet `BIEU 01` |
| `--tb-dir` | Thư mục TB từng thửa: `<TÌNH TRẠNG>_<mã xã>_<tờ>_<thửa>-TB_signed.pdf`, ví dụ `CHUACOGIAY_07498_57_310-TB_signed.pdf`. TB phải có lớp chữ, vì script đọc chữ để đối chiếu | cùng thư mục với Excel (2201 file / 1087 tờ_thửa) |
| `--don-dir` | Thư mục đơn scan: `<TÌNH TRẠNG>_<mã xã>_<tờ>_<thửa>[-don\| đon\|.don]_signed.pdf`. Mỗi file đặt theo **1** thửa của đơn | `Downloads\Bắc Lũng\Ký số\Scan đơn không giấy\Scan đơn không giấy` (164 file) |
| `--da-lam` | Các file đã chạy trước, để loại ra | 3 file ở mục 1 |
| `--bo-thua` | `tờ_thửa[:lý do]`, bỏ thửa khỏi hồ sơ (ví dụ "Scan thiếu", hoặc thửa app báo «không chọn được thửa có sẵn» – mục 8.4) | |
| `--nhom` | Chỉ định tay 1 hồ sơ bằng danh sách Số TB, ví dụ `"9575-9577,9638"` (mục 4) | |
| `--phan-size` | Số hồ sơ mỗi phần (mỗi file Excel), mặc định 25 | |
| `--app` | Thư mục `app_python` có `vbdlis_auto`, để tự kiểm bằng chính code app | `D:\Phường Việt Yên\10_VBDLIS_WINFORM_SELENIUM\app_python` |

Cột nguồn cần có: Số TB, Họ tên, CCCD, Địa chỉ thường trú, Tờ, Thửa, Địa chỉ thửa, Diện tích, Loại đất. Các cột Thôn, Nguồn gốc, Check, STT có thì dùng.

- Ô cột **Check…** (ví dụ "Check trùng tên file") có chữ, như "Scan thiếu", thì **thửa đó tự bị bỏ**.
- CCCD 11 số (Excel làm mất số 0 đầu) được thêm lại số 0, và hồ sơ đó được ghi vào can-xem.

---

## 3. Cách chạy

### 3.1 Dạng 1 (Excel tổng)

```bash
S="$HOME/.claude/skills/lap-excel-vbdlis-bac-lung/scripts/lap_excel.py"
D="$HOME/Downloads/Bắc Lũng/16. Nhất - Nội đông - 16.11.2026 - Có dấu + chữ ký (1)/15. Nhất - Nội đông - 16.11.2026 - Có dấu + chữ ký"
cd /d/tmp   # thư mục làm việc ngoài vùng dữ liệu
python -I "$S" --excel "$D/Nội đông 1087 thửa 16.11.2026_signed.xlsx" --tb-dir "$D" \
  --don-dir "$HOME/Downloads/Bắc Lũng/Ký số/Scan đơn không giấy/Scan đơn không giấy" \
  --out "D:/tmp/out_bl_dot3" --ten "Noi Dong 16-11 dot 3" \
  --da-lam "$HOME/Downloads/chay tool Bac Lung 16-11/chay tool Bac Lung 16-11/du-lieu-Noi Dong 16-11-Phan-1.xlsx" \
           "$HOME/Downloads/chay tool Bac Lung dot 2/du-lieu-Noi Dong dot 2-Phan-1.xlsx" \
           "<bản chép cố định của du-lieu-Noi Dong chua lam-Phan-1.xlsx>" \
  --app "D:/Phường Việt Yên/10_VBDLIS_WINFORM_SELENIUM/app_python"
```

### 3.2 Dạng 2 (thư mục chia theo chủ)

```bash
SK="$HOME/.claude/skills/lap-excel-vbdlis-bac-lung/scripts"
cd /d/tmp
python -I "$SK/dung_nguon_thu_muc.py" --src "D:/Xã Bắc Lũng/HỖ TRỢ VẤN ĐỀ AI/Bắc Lũng(chưa làm)" \
  --out "D:/tmp/bl_nguon_<đợt>" --ten chua-lam        # --ma-xa mặc định 7498
python -I "$SK/lap_excel.py" --excel "D:/tmp/bl_nguon_<đợt>/nguon-chua-lam.xlsx" \
  --tb-dir "D:/tmp/bl_nguon_<đợt>/tb" --don-dir "D:/tmp/bl_nguon_<đợt>/don" \
  --out "D:/tmp/out_bl_<đợt>" --ten "<tên đợt>" --da-lam <mọi file ở mục 1> --app "<app_python>"
```

`dung_nguon_thu_muc.py`:
- đọc lớp chữ mọi `TBT <tờ>_<thửa>.pdf`: Số TB, tên, CCCD, địa chỉ chủ, tờ, thửa, địa chỉ thửa, diện tích, mục đích, nguồn gốc;
- ghi `nguon-<ten>.xlsx` (sheet `BIEU 01`, mọi ô dạng chữ), sao TB vào `tb/ND_7498_<tờ>_<thửa>-TB_signed.pdf` và đơn vào `don/ND_7498_<tờ>_<thửa>-don_signed.pdf` (kiểm sha1);
- đơn `DDK <tờ>_<thửa>.pdf` gán theo tên file; `DDK.pdf` gán cho thửa có **Số TB nhỏ nhất** trong thư mục đó; tên khác thì bỏ. Xem `gan-don.csv`;
- `loi-nguon.csv`: TB không đọc ra chữ, tên file lệch tờ/thửa in trên TB (dùng số trên TB), trùng tờ_thửa hoặc trùng Số TB (bỏ cả 2), đơn tên lạ, thư mục không có đơn. **Đọc file này trước khi lập.**

Chung:
- Thời gian chạy khoảng 30 giây cho 1087 TB.
- `--ten` không được chứa `\ / : * ? " < > |`.
- Đường dẫn file đích phải dưới 250 ký tự. Nếu quá, chọn `--out` ngắn hơn.
- Mỗi lần chạy lại phải dùng `--out` mới hoặc xoá thư mục cũ. Script không ghi đè.

---

## 4. Cách nhóm thửa thành hồ sơ

1. **Nhóm theo CCCD.**
   - Một CCCD có nhiều họ tên khác nhau thì vào can-xem "CCCD nhiều tên", không lập.
   - Dòng có lỗi dữ liệu thì cả chủ vào "Dữ liệu Excel lỗi".
2. **Trong một chủ, chia theo đoạn Số TB liền nhau.** Ví dụ 9328–9330, 9575–9577 và 9638 là 3 đoạn.
   - Các đoạn **có ít nhất 1 file đơn** được gộp thành **1 hồ sơ**.
   - Đoạn **không có đơn** vào can-xem "Đoạn TB không có đơn" và **không** đưa vào hồ sơ. Lần chạy 16.11 cũ cũng làm vậy, ví dụ hồ sơ 9498 chỉ gồm 9498–9502.
   - Chủ không có đơn nào thì vào "Chủ không có đơn".
3. **Hồ sơ gồm:**
   - **Khóa TB** là Số TB nhỏ nhất của các thửa được giữ.
   - `DDK.pdf` là đơn của thửa có Số TB nhỏ nhất có đơn. Các đơn khác chỉ ghi ở Ghi chú, và hồ sơ vào can-xem "Nhiều đơn (đã gộp)".
   - Mỗi thửa một file `TBT <tờ>_<thửa>.pdf`. Có nhiều bản TB thì chọn bản `-TB_signed.pdf` đúng tên.
4. **`--nhom`** dùng khi người dùng đã xem đơn và biết rõ đơn nào gồm thửa nào.
   - Mỗi giá trị là 1 hồ sơ, ví dụ `--nhom "9575-9577,9638" "9328-9330"`.
   - Script **dừng ngay** (chưa ghi file nào) nếu: Số TB không có trong Excel, các Số TB thuộc nhiều CCCD khác nhau, Số TB nằm ở 2 nhóm, hoặc sai dạng.
   - Nhóm thiếu đơn, thiếu file TB, hoặc TB PDF lệch Excel thì **không dừng**: nhóm đó vào can-xem (Loại có tiền tố "Nhóm --nhom: ") và script vẫn lập các hồ sơ khác.
   - Nhóm tay **bỏ qua** quy tắc "CCCD đã làm", nhưng **không** bỏ qua "thửa đã làm". Nhóm có thửa nằm trong `--da-lam` thì bị chặn và vào can-xem "Nhóm --nhom trùng thửa đã làm".
5. **Đã làm** (`--da-lam`):
   - Mọi thửa của chủ đã có trong file đã làm: bỏ qua, chỉ đếm.
   - Chủ có thửa hoặc CCCD đã làm mà vẫn còn thửa chưa làm: vào can-xem "Chủ đã làm một phần", kèm lý do lần trước đã bỏ (đọc từ Ghi chú "bỏ thửa: …"). **Không tự lập hồ sơ**, vì phần còn lại có thể đã bị bỏ có chủ ý, hoặc là một đơn riêng.

---

## 5. Đầu ra (trong `--out`)

| File | Nội dung |
|---|---|
| `du-lieu-<ten>-Phan-<k>.xlsx` | Sheet `DuLieu`, 19 cột (TB, Dòng, Họ tên, Ngày sinh, Năm sinh, Giới tính, Loại giấy tờ, Số giấy tờ, Số tờ, Số thửa, Diện tích, MĐSD, Nguồn gốc, Thời hạn, Địa chỉ, Số biên nhận, Địa chỉ tài sản, Giấy tờ, Ghi chú). Mọi ô dạng chữ `@`. Mỗi hồ sơ gồm 1 dòng `Người nộp`, 1 dòng `Chủ 1` và các dòng `Thửa 1…n`. Cột Số biên nhận để trống; **app tự điền khi chạy thật A** |
| `<ten> - Phan <k>/TB <khóa>/` | `DDK.pdf` + `TBT <tờ>_<thửa>.pdf`, là bản sao đã kiểm sha1 |
| `danh-sach-<ten>.csv` | Hồ sơ đã lập: TB, phần, thôn, họ tên, CCCD, ngày sinh (trống), giới tính, số thửa, các tờ_thửa, file đơn, ghi chú. Ghi lại sau mỗi phần; `can-xem` ghi trước khi sao chép file |
| `can-xem-<ten>.csv` | Việc người dùng phải xem (mục 6) |
| `bao-cao-<ten>.txt` | Số liệu, cần xem theo loại, ghi chú Nguồn gốc và Ngày sinh, danh sách TB từng phần, kết quả tự kiểm bằng code app |

Trên dòng **Người nộp**, cột Giấy tờ ghi `Đơn đăng ký+GT`. Cột Ghi chú ghi `[bỏ thửa: thửa/tờ (lý do), …; ]TB Excel a–b; đơn: <file>[; đơn khác: …]`. Đây là cùng dạng với các lần chạy 16.11 trước, và `--da-lam` đọc lại được.

---

## 6. Đọc `can-xem` và xử lý

| Loại | Xử lý |
|---|---|
| Chủ đã làm một phần | **KHÔNG chạy lại A/B hồ sơ cũ.** Thửa đã bỏ lần trước ("Thửa đất đã tồn tại", "Scan thiếu") thì bỏ qua. Đoạn còn lại có đơn riêng chưa làm thì xem đơn, rồi chạy đợt mới với `--nhom <Số TB của đoạn đó>` |
| Đoạn TB không có đơn | Mở đơn của đoạn khác cùng chủ. Đơn có liệt kê các thửa này thì chạy lại với `--nhom <đoạn có đơn>,<đoạn này>`. Không có thì chờ scan đơn |
| Nhiều đơn (đã gộp) | Xem các đơn. Cùng 1 hồ sơ thì giữ nguyên. Là các đơn riêng thì chạy lại với `--nhom` cho từng đơn |
| Nhóm --nhom trùng thửa đã làm | **KHÔNG chạy lại A/B hồ sơ cũ.** Bỏ các Số TB này khỏi `--nhom`. Nếu thực sự chưa làm thì kiểm lại các file `--da-lam` |
| Chủ không có đơn | Tìm đơn scan (có thể đặt tên theo thửa khác, hoặc nằm trong "Đơn không khớp thửa nào"); sửa tên **bản sao** hoặc dùng `--nhom` |
| Đơn không khớp thửa nào | Tên file đơn ghi tờ_thửa không có trong Excel. Mở đơn xem thửa thật, rồi báo người lập Excel hoặc đổi tên bản sao |
| CCCD nhiều tên | Xem thẻ CCCD trong đơn, sửa tên hoặc CCCD trong **bản sao** Excel |
| Đã bỏ thửa | Thông tin: thửa không nằm trong hồ sơ (do `--bo-thua` hoặc cột Check) |
| CCCD thêm số 0 | Soát thẻ |
| Thiếu file TB / Lệch TB PDF / Dữ liệu Excel lỗi | Sửa nguồn (bản sao) hoặc dùng `--bo-thua`, rồi chạy lại |
| Tên file đơn lạ / Đơn trùng tờ_thửa | Mở file xem, chọn đúng file |

**"Thửa đất đã tồn tại" không còn là lý do bỏ thửa** (từ np_lib 43, 01/12/2026). Thửa đã có trong CSDL bản đồ địa chính thì app tự vào «Tra cứu thửa đất» và chọn đúng thửa đó (mục 8.3). **Không** thêm `--bo-thua` cho các thửa này khi lập Excel mới. Khi app báo **không chọn được** thửa có sẵn thì app bỏ thửa đó và chạy tiếp; xử lý theo mục 8.4.

**Mã app trong repo này (`bac-lung/app_python/`, np_lib v44, 03/12/2026) không có bước «Tra cứu thửa đất»** (bản JS v43 trong lịch sử repo cũng không có). Gặp «Thửa đất đã tồn tại» ở Nhập đơn thì app dừng TB đó (W-TONTAI-MOITHUA, TB `✗ Lỗi`) và **không lưu đơn thiếu thửa** (theo tiện ích 1.22.3); ở Tiếp nhận (thửa đầu) chỉ ghi chú W-THUA-TONTAI rồi làm tiếp. ⟨CẦN XÁC NHẬN: với v44, thửa biết trước là đã có trong CSDL thì lập Excel có `--bo-thua` hay để app dừng TB⟩

---

## 7. Kiểm trước khi đưa vào app

1. Với `--app`, `bao-cao` phải có **⛔ 0**. Cảnh báo `⚠P09` (file `DDK` chưa phải bản ký số) xuất hiện **1 lần mỗi hồ sơ là bình thường**. Từ np_lib v44 app không kiểm file Giấy tờ (không còn `⚠P10`) và file `TBT` chưa ký không tạo P09; các lần chạy 16.11 ở mục 9 dùng app cũ nên có thêm `⚠P10`.
2. **Họ tên** lấy theo Excel/TB. Soát với thẻ CCCD trong đơn trước khi chạy: lần trước có 1/53 hồ sơ sai họ.
3. **Ngày sinh để trống** (nguồn không có). Năm sinh và giới tính suy từ CCCD 12 số: số thứ 4 cho thế kỷ và giới tính, số 5–6 cho năm.
4. **Chỉ có 1 chủ** (`Chủ 1`) mỗi hồ sơ, vì Excel nguồn mỗi dòng 1 người. Đơn có vợ chồng hoặc người sử dụng chung thì thêm dòng `Chủ 2` vào **bản sao** Excel trước khi chạy B.
5. **Nguồn gốc: cột Nguồn gốc trong file để trống, app dùng giá trị mặc định** `Nhà nước giao đất không thu tiền sử dụng đất`. Nguồn và TB ghi `Công nhận QSD đất như giao đất không thu tiền` cho mọi thửa (1087 thửa đợt 16.11, 238 thửa đợt chưa làm). Hai chuỗi này khác nhau. **Chưa được người dùng chốt: báo người dùng quyết**; không tự đổi mặc định của app.
6. Thời hạn để trống, app dùng mặc định theo mục đích sử dụng.
7. **Đóng file `du-lieu-…xlsx` trong Excel trước khi chạy thật**, để app ghi được Số biên nhận vào file (mục 8.2).

---

## 8. Chạy app với file vừa lập (đã chạy thật 01/12/2026)

### 8.1 Thông số đúng cho Bắc Lũng (đã kiểm trên https://bgi.mplis.gov.vn)

| Ô / cài đặt | Giá trị |
|---|---|
| Phường/Xã khi tiếp nhận | `Xã Bắc Lũng (Huyện Lục Nam)` |
| Quy trình | `XA_KH2959` |
| Số biên nhận | 15 chữ số, VBDLIS cấp lúc Lưu hồ sơ, ví dụ `7498120260xxxxx` |
| Tài khoản lãnh đạo (Chuyển tiếp → «3. Lãnh đạo UBND xã») | `<tk-lanh-dao>` (tài khoản lãnh đạo xã, điền ở tab Cài đặt). Gõ sai 1 chữ → lỗi W-CHONNGUOI |
| Tài khoản chuyên viên chạy A+B | lần thử dùng `<tk-chuyen-vien>` cho cả A và B (Chrome cổng 9223, luồng L2). Phân vai thật Thảo/Bình: skill `ho-so-dat-dai-bac-lung` mục 3. **v44:** như Việt Yên, 1 tài khoản đăng nhập chạy cả A, B, C; tab Cài đặt có 3 ô «Tài khoản đang dùng», «Chuyên viên nhận (bước 2 và 5. Trả kết quả)», «Lãnh đạo nhận (3. Lãnh đạo UBND xã)» |

### 8.2 Trình tự

1. Nạp `du-lieu-…-Phan-<k>.xlsx` và thư mục `<ten> - Phan <k>` vào app; kiểm ⛔ 0.
2. Người dùng tự đăng nhập Chrome của luồng (không nhập mật khẩu hộ).
3. Chạy **A + B** liền nhau (chế độ chạy thật). Mỗi hồ sơ:
   - A: Mở Tiếp nhận → Phường/Xã, Quy trình → Thêm thửa đầu → Người nộp → **⚠ Lưu hồ sơ** (VBDLIS cấp SBN, app ghi vào Excel, bản cũ của file ở `%LOCALAPPDATA%\VbdlisAuto\sao-luu\`) → Mở Xử lý hồ sơ → Chuyển tiếp → Chuyên viên → **⚠ Thực thi**. Từ v44 không còn bước Đính kèm giấy tờ.
   - B: Tìm hồ sơ theo SBN → Nhập đơn (kiểm Mã đơn, **⚠ Lấy Số thứ tự hồ sơ**, thông tin đơn, chủ, từng thửa) → Đối chiếu → **⚠ Lưu đơn – Hoàn tất** → Chuyển tiếp → Lãnh đạo (app tự tích «Đã xử lý» cho 2 tác vụ Nhập đăng ký và Giấy tờ đính kèm) → **⚠ Thực thi**.
   - Xong thì trạng thái **◐ Đã chuyển LĐ**. Hồ sơ rời khỏi «Xử lý công việc» của chuyên viên.
4. **Chờ lãnh đạo ký và chuyển về**, rồi mới chạy **C**: **⚠ Cập nhật dữ liệu pháp lý** → **⚠ Lưu kho hồ sơ quét** (Đơn đăng ký + từng Thông báo thửa) → **⚠ Kết ISO** → Chuyển tiếp «5. Trả kết quả» (app tích bù các ô «Đã xử lý» còn thiếu) → **⚠ Thực thi** → mở lại hồ sơ → **⚠ Trả hồ sơ**. C tìm hồ sơ theo SBN trong Excel và cần thư mục Thông báo (file Đơn đăng ký `DDK` + Thông báo từng thửa `TBT`).
5. Sau đợt: thêm file `du-lieu-…` vừa chạy vào danh sách `--da-lam` (mục 1).

File đang mở trong Excel lúc VBDLIS cấp số → app chỉ báo ⚠ «chưa ghi được Số biên nhận vào Excel». Đóng file rồi dùng **«Dò số biên nhận»** trong app để ghi lại. Chế độ demo cấp số giả và **không** ghi vào file.

### 8.3 App tự xử lý (không cần làm tay)

- **Lưu kho hồ sơ quét** (giai đoạn C, từ v44): app thêm 1 dòng Đơn đăng ký + 1 dòng `TBT <tờ>_<thửa>` cho mỗi thửa rồi tải file tương ứng lên (ưu tiên bản ký số); dòng đã có tập tin thì bỏ qua. Bước «Đính kèm giấy tờ» cũ (có kiểm «Đã ký số») không dùng nữa.
- **Thửa đã tồn tại trong CSDL**: app vào «Tra cứu thửa đất», tìm theo tờ/thửa và chọn thửa đó, chỉ khi khớp cả tờ, thửa, diện tích và MĐSD. Ví dụ TB 9628, thửa 15/456. (Mô tả theo lần chạy thật 01/12/2026; mã app trong repo này, kể cả v44, **không có bước này** – xem mục 6.)
- **B hỏng sau khi «⚠ Lưu đơn – Hoàn tất» đã có xác nhận**: lần chạy sau app chỉ làm Tìm hồ sơ → Chuyển tiếp → Lãnh đạo → ⚠ Thực thi, **không Lưu đơn lần 2**.
- Xong một giai đoạn thì lỗi của lần hỏng trước được xoá khỏi trạng thái.

### 8.4 Lỗi đã gặp khi chạy thật và cách xử lý

| Trạng thái / mã | Nghĩa | Làm gì |
|---|---|---|
| **⚠ Cần kiểm tra tay** – M-LUUHOSO, M-THUCTHI (kèm K-TIMEOUT, W-HOPLA…) | App đã bấm nút ⚠ (Lưu, Thực thi) nhưng chưa thấy trang xác nhận. TB bị khóa | **Không chạy lại.** Mở VBDLIS xem bước đó đã ăn chưa. Đã ăn → chuột phải TB, chọn «Đã kiểm — đánh dấu xong bước này». Chắc chắn chưa ăn → «Cho chạy lại từ đầu giai đoạn» |
| W-KHONGTHAYHS ở «Tìm hồ sơ» | Không thấy SBN trong «Xử lý công việc» của tài khoản đang chạy | Hồ sơ chưa tới lượt hoặc đã chuyển đi (ví dụ đã sang lãnh đạo). Tra trên VBDLIS xem ai đang giữ; đừng chạy lại A |
| W-CHONNGUOI | Cửa sổ Chọn người không có đúng 1 dòng tài khoản cần chọn | Kiểm ô «Lãnh đạo nhận (3. Lãnh đạo UBND xã)» ở tab Cài đặt của app = `<tk-lanh-dao>`, rồi chạy lại B (app không Lưu đơn lần 2, mục 8.3) |
| ⚠ W-TONTAI-MOITHUA «không chọn được thửa có sẵn – <lý do>» | Thửa đã có trong CSDL nhưng không khớp chắc (lệch diện tích/MĐSD, nhiều kết quả). App **bỏ thửa đó và chạy tiếp** hồ sơ, nên đơn trên VBDLIS **thiếu thửa này**. **App v44:** gặp «Thửa đất đã tồn tại» thì dừng cả TB (`✗ Lỗi`), không lưu đơn thiếu thửa | Thêm thửa đó tay vào đơn trên VBDLIS (đối chiếu với TB) trước khi lãnh đạo ký. Hồ sơ chưa qua A thì có thể lập lại với `--bo-thua <tờ>_<thửa>:"<lý do>"` vào `--out` mới |

---

## 9. Kết quả các đợt

### Nội đông 16.11 (01/12/2026)

- Nguồn: 1087 thửa, 148 chủ, 164 file đơn.
- Hai lần chạy trước đã làm 391 thửa của 53 chủ.
- Chạy với `--da-lam` cả 2 file cho **90 hồ sơ, 632 thửa, 4 phần** (25 / 25 / 25 / 15). Tự kiểm bằng app: ⛔ 0, chỉ có ⚠P09 và ⚠P10.
- Can-xem:
  - Chủ đã làm một phần: 10 (8 chủ chỉ còn thửa lần trước đã bỏ có lý do; 1 chủ còn đoạn 9021–9027 không có đơn; 1 chủ còn đoạn 9328–9330 có đơn riêng chưa làm, nếu đúng là đơn riêng thì chạy `--nhom "9328-9330"`);
  - Nhiều đơn (đã gộp): 9;
  - Đơn không khớp thửa nào: 6;
  - Chủ không có đơn: 4 (8715–8725, 8776, 9239, 9433–9442);
  - CCCD nhiều tên: 1 (9195–9628, 3 tên).
- Đối chiếu: chạy không `--da-lam` thì nhóm **trùng các lần trước**, trừ 2 loại khác biệt:
  - thửa VBDLIS báo "Thửa đất đã tồn tại" mà lần trước bỏ lúc chạy;
  - hồ sơ 9575 của đợt 2 (`--nhom "9575-9577,9638"` lập lại đúng).

### Bắc Lũng (chưa làm) (01/12/2026, dạng 2)

- Nguồn: 33 thư mục chủ, 238 TB, 37 đơn. `dung_nguon_thu_muc.py`: 1 thư mục không có đơn.
- Với `--da-lam` 2 file 16.11: 28 chủ đã làm hết, 2 chủ làm một phần → **2 hồ sơ, 13 thửa** (TB 9356: 12 thửa; TB 9628: 1 thửa). ⛔ 0, ⚠P09×2, ⚠P10×2.
- **Chạy thật A+B** (L2, `<tk-chuyen-vien>`):
  - TB 9356: chạy liền, không lỗi, SBN `7498120260xxxxx`, ◐ Đã chuyển LĐ;
  - TB 9628: SBN `7498120260xxxxx`, thửa 15/456 có sẵn trong CSDL, qua mấy lần sửa app (np_lib 43), ◐ Đã chuyển LĐ.
  - Cả 2 SBN đã được app ghi vào `D:\tmp\out_bl_cl\du-lieu-Noi Dong chua lam-Phan-1.xlsx`.
- Lập lại với `--da-lam` thêm file trên → **0 hồ sơ** (30 chủ đã làm hết). Còn lại cần người dùng xem:
  - 9021–9027 (7 thửa): chủ đã làm một phần, đoạn này không có đơn;
  - 9328–9330 (3 thửa): chủ đã làm một phần, có đơn `DDK 57_40` → nếu là đơn riêng thì `--nhom "9328-9330"`;
  - 9433–9442 (10 thửa): chủ không có đơn;
  - đơn `56_677`: không khớp thửa nào trong TB.
- Còn chờ: lãnh đạo ký 9356 và 9628, rồi chạy C.

---

## 10. Giới hạn

- Không OCR đơn, vì đơn là ảnh scan. Ghép đơn với thửa **chỉ theo tên file đơn**. Muốn chắc thửa thuộc đơn nào thì phải mở đơn xem (skill `ho-so-dat-dai-bac-lung`, mục 6).
- Đọc TB bằng lớp chữ PDF, đối chiếu với Excel: Số TB, tên, CCCD, tờ/thửa, diện tích, mục đích. TB không có lớp chữ thì không đối chiếu được (dạng 2: vào `loi-nguon.csv`).
- Dạng 2: Excel nguồn dựng **từ chính TB**, nên bước đối chiếu TB ↔ Excel của `lap_excel.py` luôn khớp; phải soát tên với thẻ CCCD trong đơn (mục 7.2).
- Chỉ nhận CCCD 12 số (11 số thì thêm 0 đầu). CMND 9 số → "Dữ liệu Excel lỗi": dùng `--bo-thua` cho các thửa đó và nhập tay trên VBDLIS, hoặc đổi sang số CCCD (theo thẻ) trong **bản sao** Excel.
- Cột "Địa chỉ tài sản" trong file du-lieu chỉ để soát; app không đọc cột này.
- `--da-lam` phải kèm ít nhất 1 file; file hỏng hoặc sai dạng thì script dừng.
- Mẫu tên file và tên cột lấy theo đợt Nội đông 16.11 và đợt chưa làm. Đợt hoặc thôn khác đặt tên khác thì sửa `TB_RE`, `DON_RE`, `COT_NGUON` (lap_excel) hoặc `TBT_RE`, `DDK_RE`, các mẫu chữ trong `doc_tb` (dung_nguon_thu_muc), rồi thử lại và đối chiếu.
