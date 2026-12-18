# VBDLIS Tự Động – Bắc Lũng

Ứng dụng Windows tự động nhập liệu hồ sơ đăng ký đất đai lên hệ thống VBDLIS cho xã Bắc Lũng.
Nghiệp vụ giống bản Việt Yên — điểm khác duy nhất là ở bước **Lưu kho hồ sơ quét (giai đoạn 3)**:
mỗi hồ sơ cần 1 file Đơn đăng ký và **1 Thông báo riêng cho mỗi thửa** (thay vì 1 Thông báo chung cho cả hồ sơ như Việt Yên).

**Tình trạng v44:**

- Chế độ **Thật** chạy được cả 3 giai đoạn A / B / C.
- Chế độ **Mô phỏng** dùng để tập: không mở VBDLIS, tung lỗi giả, bật/tắt được mọi tính năng.
- **Chạy thử** mặc định bật — app dừng ngay trước nút không hoàn tác đầu tiên; nên kiểm tra kỹ trước khi tắt.

---

## Tra lỗi theo TB

Mở **Chi tiết TB** từ bảng dữ liệu để xem nhật ký của hồ sơ đang chọn. Trong file **Xuất kết quả**, trang tính **Nhật ký chạy** cho phép lọc theo lượt, số TB, luồng, bước và lần thử.

## Quy trình chuẩn 1 lượt

Thanh 4 bước ở đầu cửa sổ dẫn từng thao tác:
**1. Cài đặt → 2. Dữ liệu → 3. Chạy → 4. Kết quả**

### Bước 1 — Cài đặt

Chỉ làm một lần đầu (hoặc khi đổi tài khoản / quy trình).

1. Mở tab **Cài đặt** (bấm «1. Cài đặt» hoặc bấm vào dòng chữ xanh «Tài khoản, quy trình, Tự Kết ISO… → tab «Cài đặt»» trong hộp bên phải).
2. Chọn **Chế độ chạy: Thật (VBDLIS)** khi chạy thật; để **Mô phỏng** khi tập.
3. Điền «Tài khoản đang dùng», «Chuyên viên nhận», «Lãnh đạo nhận» theo đúng tên hiện ở đầu trang VBDLIS.
4. Kiểm tra «Phường/Xã» (`7498`) và «Quy trình» (`BNI_XA_KH2959_DK_KCG`) đã đúng.
5. Bấm **«Lưu cài đặt»**.
6. Chuyển sang tab **Luồng & đăng nhập**, chọn số luồng (thường 1–3), chọn kiểu đăng nhập.
7. Bấm **«Đăng nhập…»** (hoặc nút «Mở Chrome đăng nhập» / «Tự động đăng nhập…» trên tab), hoàn tất đăng nhập, bấm **«Kiểm tra»** cho từng luồng. Chấm tròn ● xanh lá = sẵn sàng.

> Phiên đăng nhập giữ trong hồ sơ Chrome (`%LOCALAPPDATA%\VbdlisAuto\profiles\wN`). Lần sau mở app không cần đăng nhập lại cho tới khi VBDLIS tự hết hạn phiên.

### Bước 2 — Dữ liệu

1. Bấm **«Chọn file…»** trong hộp «2. Dữ liệu» — chọn file Excel (`.xlsx`) hoặc CSV UTF-8. Chưa có file thì bấm **«Tạo file mẫu…»** (cùng hộp): app tạo `mau_dung.xlsx` (dữ liệu giả, đủ cột) và `mau_co_loi.xlsx` (cố ý có lỗi để xem phần kiểm tra) rồi hỏi nạp luôn `mau_dung.xlsx`.
2. App kiểm tra ngay. Nhãn màu cho biết số lỗi chặn (đỏ), tự chuẩn hóa (xanh dương), cảnh báo (cam).
3. Sửa lỗi nếu cần: bấm **«✎ Sửa dữ liệu»** (Ctrl+E) hoặc sửa trực tiếp trong Excel rồi bấm **«Kiểm tra»**. Cần gửi danh sách lỗi cho người lập Excel thì bấm **«Xuất TB lỗi…»**: app ghi file `<tên file>_loi_<ngày giờ>.xlsx` cạnh file nguồn.
4. Dán đường dẫn thư mục Thông báo vào ô «Thư mục Thông báo» (hoặc bấm **«Chọn…»**). Chỉ giai đoạn 3 cần thư mục này (Tiếp nhận và Nhập đơn không dùng file).
5. Thêm / đổi file trong thư mục thì bấm **«Tự lọc»**: app quét lại và ghép file Đơn đăng ký + Thông báo thửa vào từng TB.

### Bước 3 — Chạy

1. Trong hộp «3. Chạy», tích các giai đoạn cần làm:
   - **1. Tiếp nhận** – tạo hồ sơ mới, cấp Số biên nhận.
   - **2. Nhập đơn** – nhập đơn đăng ký, chuyển Lãnh đạo.
   - **3. Hoàn tất & trả hồ sơ** – 3 tác vụ ⚠ (Cập nhật dữ liệu pháp lý, Lưu kho hồ sơ quét, Kết ISO) → Thực thi → Trả kết quả → Trả hồ sơ. Ô hiện mờ khi chưa gán thư mục Thông báo: bấm vào ô để chọn thư mục; bỏ tích = bỏ gán thư mục.
2. Giữ **«Chạy thử»** bật (mặc định). Lượt đầu chạy thử sẽ dừng ngay trước nút không hoàn tác đầu tiên (trạng thái `◇`). Ô **«Chỉ chạy luồng»** (cùng hộp) để trống = mọi luồng; gõ `2` (chỉ L2), `2,3` hoặc `2-4` để giới hạn.
3. Bấm **«▶ Chạy»** (hoặc F5).
4. Theo dõi tiến độ ở hộp «Điều khiển» (đáy khung bên phải) và bảng dữ liệu giữa cửa sổ.
5. Xem lại kết quả (bước 4) và tab «Tổng quan»; nếu ổn thì **bỏ tích «Chạy thử»** rồi bấm **«▶ Chạy»** lại để thực hiện thật.

> Khuyên: luôn chạy thử ít nhất một lượt, kiểm tra tab «Giấy tờ» và «Tổng quan», rồi mới tắt Chạy thử.

### Bước 4 — Kết quả

1. Bấm **«Xuất …\_ketqua»** để lưu file Excel kết quả (thêm 7 cột Trạng thái, Bước, Lỗi, Cảnh báo, Thời điểm, Luồng, Ảnh lỗi và sheet Tổng hợp).
2. Nếu có ảnh chụp lỗi, bấm **«Ảnh lỗi»** để xem.

---

## Bố cục cửa sổ

```
┌ Tệp  Chạy  Xem  Nâng cao ────────────────────────────────────────────────────────────────────────┐
│ 1. Cài đặt › 2. Dữ liệu › 3. Chạy › 4. Kết quả        Tiếp theo: …                               │
├──────────────────────────────────────────────────────────────────┬───────────────────────────────┤
│ [Tổng quan][Luồng & đăng nhập][Giấy tờ][Cài đặt]                 │ 1. Cài đặt · Phiên đăng nhập  │
│  ô đếm · bảng luồng · bảng lỗi kiểm tra dữ liệu                  │    trạng thái + «Đăng nhập…»  │
├ Bảng dữ liệu Excel ──────────────────────────────────────────────┤ 2. Dữ liệu: file Excel,       │
│ [Tìm…]       ✎ Sửa dữ liệu  » Chạy lại lỗi KT (khi có)  x/y dòng │    thư mục Thông báo          │
│ [Tất cả][Chưa chạy][Dở dang][✓ Xong][⏸ Hoãn]…  (hàng riêng)      │ 3. Chạy: giai đoạn 1/2/3,     │
│ □ │ Số TB │ Số biên nhận │ Trạng thái │ Bước │ Vấn đề / Lỗi │ …  │    Chạy thử, Ẩn Chrome        │
├ Thông báo lỗi ───────────────┬ Nhật ký hoạt động ────────────────┤ 4. Kết quả: Xuất, Ảnh lỗi     │
│ mã lỗi · TB · cách xử lý     │ giờ · luồng · việc đang làm       │ Hồ sơ đang chọn  ‹ TB ›       │
│                              │                                   │ Điều khiển: ▶ Chạy ‖ ■ (đáy)  │
├──────────────────────────────┴───────────────────────────────────┴───────────────────────────────┤
│ Tổng N TB · ✓ · ◐ · ⚠ · ✗ · Chờ                              Chế độ: Mô phỏng · Chạy thử         │
└──────────────────────────────────────────────────────────────────────────────────────────────────┘
```

**Thanh 4 bước** (đầu cửa sổ): bấm vào tên bước → app cuộn / chuyển tới đúng chỗ cần làm. Màu: xanh lá = xong, cam = cần xem, đỏ = đang chặn, xanh dương = việc tiếp theo, xám = chưa tới.

**Các tab phía trên:**

- **Tổng quan**: đếm TB theo trạng thái, bảng luồng (bấm đúp ẩn/hiện Chrome), bảng lỗi kiểm tra dữ liệu.
- **Luồng & đăng nhập**: đây là nơi DUY NHẤT để đổi số luồng, kiểu đăng nhập (Thủ công / Tự động), thư mục phiên Chrome.
- **Giấy tờ**: kiểm tra file PDF đã gán cho từng TB; bấm đúp để mở file.
- **Cài đặt**: tài khoản, quy trình, Kết ISO, thửa đất, chế độ nhẹ… (cuộn được).

**Khung bên phải** (suốt chiều cao): các hộp 1–4 và Hồ sơ đang chọn ở trên; hộp «Điều khiển» luôn ghim ở đáy.

**Bảng dữ liệu** (giữa): bấm ô □ cột đầu để tick TB; tick rồi bấm **«▶ Chạy»** = chạy riêng các TB đã tick. Chuột phải dòng để sửa, xóa, đặt trạng thái, dò số biên nhận, chạy riêng TB đó. Bấm đúp → cửa sổ Chi tiết TB.

**Thanh dưới**: hai ô log — «Thông báo lỗi» chỉ hiện ⛔ và ⚠; «Nhật ký hoạt động» hiện tất cả.

**Thanh trạng thái đáy**: tóm tắt số TB theo trạng thái; nhãn phải hiện chế độ hiện tại (Mô phỏng / Thật, Chạy thử / THẬT) — đỏ khi chạy thật không chạy thử.

---

## Thư mục Thông báo (hồ sơ quét)

### Cấu trúc kiểu 03/12/2026 (mỗi hồ sơ một Thông báo gộp mọi thửa)

```
<thư mục đợt>/                                   ← chọn thư mục này
    Thôn Mẫu 03.12/
        TB 9201/                                 ← thư mục app dùng (đủ Đơn + Thông báo)
            KH 2959.07498.57.40-57.41.DDK.pdf    ← nguyên đơn (kèm Giấy tờ)
            KH 2959.07498.57.40-57.41.TBXN.pdf   ← Thông báo đã ký số, đóng dấu
    TB WORD - CÓ CHỮ KÝ (TB 9201-9203)/TB 9201/…docx          ← bỏ qua (không phải PDF)
    TB PDF - CÓ CHỮ KÝ VÀ DẤU (TB 9201-9203)/TB 9201/…TBXN.pdf ← chỉ có Thông báo → xếp sau thư mục thôn
```

- Một số TB có nhiều thư mục `TB <số>` → app dùng thư mục đủ Đơn + Thông báo nhất; 2 thư mục cùng mức → cảnh báo P14.
- Tên `KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK|TBXN.pdf` phải ghi đúng bộ thửa của hồ sơ (so bỏ số 0 đầu; thửa
  ngoài hồ sơ → P05 chặn). Có bản `…_signed.pdf` thì lấy bản đó.
- Tên quá 200 ký tự (tính cả `.pdf`, P12) thì chia thành k bản **giống hệt nhau** (chép nguyên byte), mỗi bản một đoạn
  thửa liên tiếp, vd `KH 2959.07498.58.3.TBXN.pdf` + `KH 2959.07498.57.40-57.41.TBXN.pdf`. App nhận nhóm khi các bản
  cùng dung lượng, thửa không trùng và gộp lại đủ bộ thửa; **chỉ đẩy 1 bản** (bản chứa thửa đầu). Khác dung lượng /
  thiếu thửa → P01 chặn, không đẩy bừa.
- Có Thông báo gộp thì file `TBT` cùng thư mục không dùng (P04). Số định danh khác `07498` → P13.

### Cấu trúc kiểu các đợt trước (mỗi thửa một Thông báo)

```
<thư mục gốc>/
    TB 1/
        DDK.pdf                  ← Đơn đăng ký (tên chứa "ddk" hoặc "don dang ky")
        TBT 12_345.pdf           ← Thông báo thửa tờ 12, thửa 345
        TBT 12_346.pdf           ← Thông báo thửa tờ 12, thửa 346
    TB 2/
        DDK.pdf
        TBT 56_399.pdf
    Nội đồng/                    ← thư mục phụ chứa TBT dùng chung
        TBT 99_901.pdf
        TBT 99_902.pdf
```

- Thư mục con `TB <số>` được tìm sâu tối đa 3 tầng.
- Mỗi thư mục `TB <số>`: chỉ quét file trực tiếp bên trong (không đệ quy thêm).
- TBT thiếu trong thư mục TB sẽ được tìm trong toàn bộ thư mục gốc (3 tầng).

### Mẫu tên file nhận ra

| Loại | Tên file mẫu | Ghi chú |
|------|-------------|---------|
| DDK | `KH 2959.07498.57.40-57.41.DDK.pdf`, `DDK.pdf`, `DON DANG KY_07498_signed.pdf` | Tên `KH …` kiểu 03/12, hoặc chứa `ddk` / `don dang ky` |
| TBXN | `KH 2959.07498.57.40-57.41.TBXN.pdf`, `TBXN_07498_signed.pdf` | Tên `KH …`: Thông báo gộp mọi thửa (kiểu 03/12); tên khác: dùng khi không có TBT nào (1 TB chung) |
| TBT | `TBT 12_345.pdf`, `CHUACOGIAY_07498_12_345-TB_signed.pdf` | Số tờ + số thửa + `tb` hoặc `tbt` |
| GT | `GIAY TO_07498_signed.pdf` | Không dùng ở Bắc Lũng v44 |

Thứ tự đẩy lên khi Lưu kho: **DDK trước**, rồi Thông báo: `KH ….TBXN.pdf` gộp mọi thửa (1 file) nếu có; không thì lần lượt từng **TBT theo thứ tự thửa**; không có TBT nào khớp thì dùng TBXN tên khác (1 file, giống Việt Yên).

App ưu tiên bản `_signed` khi có nhiều file cùng loại.

> **Điểm cần xác nhận (xem mục «Điểm cần xác nhận trên trang thật»):** tên mục «Tên giấy tờ» cột trên trang Lưu kho VBDLIS cho dòng DDK và TBT.

---

## Đăng nhập một lần cho mỗi luồng

### Thủ công

1. Tab **Luồng & đăng nhập** → bấm **«Mở Chrome đăng nhập»** (hoặc **«Đăng nhập…»** bên phải → nút «Mở Chrome» từng luồng).
2. Trong cửa sổ Chrome vừa mở: gõ tài khoản, mật khẩu, mã **Google Authenticator** trực tiếp trên trang VBDLIS. App không lưu mật khẩu và không lưu mã OTP.
3. Bấm **«Kiểm tra»** → chấm ● xanh lá = OK.

### Tự đăng nhập hàng loạt

1. Tab **Luồng & đăng nhập** → chọn radio **«Tự động»**.
2. Bấm **«Tự động đăng nhập…»** trên tab (hoặc **«Đăng nhập…»** ở hộp bên phải) → cửa sổ LoginDialog → điền tài khoản, mật khẩu (giữ trong bộ nhớ, không ghi file), bật ô «Tích «lưu 24h»» nếu muốn, bấm **«① Điền mật khẩu – mọi luồng»** (đang chọn sẵn vài luồng trên tab thì nút ghi «① Điền mật khẩu (n luồng đã chọn)»).
3. Gõ mã Google Authenticator (dùng chung 1 mã TOTP cho các luồng đang chờ), bấm **«② Gửi mã cho các luồng đang chờ»**.
4. Gặp CAPTCHA: app thử AI slider trước; nếu không được thì đưa cửa sổ Chrome lên để người dùng kéo tay.

Quy tắc bắt buộc:
- **1 luồng = 1 tab VBDLIS**. Từ 2 tab trở lên trên cùng luồng → lỗi phiên.
- Không chép cookie giữa các luồng; mỗi luồng tự đăng nhập.
- **Ẩn Chrome** chỉ đưa cửa sổ ra ngoài màn hình, phiên vẫn còn.

---

## Chạy nhiều luồng

### Công đoạn tự xác định

App tự quyết định mỗi TB cần làm phần nào dựa trên trạng thái hiện tại — không cần chọn tay từng TB:

| Trạng thái TB | Lượt chạy sẽ làm |
|---|---|
| Chưa chạy | A: Tiếp nhận → cấp SBN → Chuyển CV → B: Nhập đơn → Chuyển LĐ → dừng chờ |
| ◐ Đã chuyển LĐ | C: Pháp lý → Lưu kho → Kết ISO → Thực thi → Trả hồ sơ → ✓ Xong |
| ○ Đã tiếp nhận | B: Nhập đơn (theo Số biên nhận đã có) → Chuyển LĐ → dừng chờ |
| ✓ Xong / ⏸ Tạm hoãn | Bỏ qua |

**Dừng chờ Lãnh đạo ký** là bình thường: sau khi B xong, app không làm C ngay trong cùng lượt. Lượt chạy sau tự làm tiếp C khi thấy hồ sơ ở «Xử lý công việc».

**Chạy lẻ ở màn hình đang mở** (menu **«Chạy → Chạy ở màn hình đang mở trên Chrome (chạy lẻ 1 bước)…»**, chỉ dùng ở chế độ Thật): bạn tự mở hồ sơ trên Chrome của 1 luồng; app đọc màn hình (chỉ đọc), nhận TB, hỏi lại rồi mới làm. Đang mở 1 cửa sổ tác vụ (vd. Nhập đơn đăng ký, Lưu kho hồ sơ quét) → app chỉ làm tác vụ đó; chỉ mở «Quy trình xử lý» → app làm hết giai đoạn đó, bỏ bước tìm hồ sơ. Màn hình app không làm được thì app báo lý do và không bấm gì.

### Nút ⚠ — các bước không hoàn tác

Các bước ⚠ (theo `engine.plan_steps`):
- **1. Tiếp nhận:** `⚠ Lưu hồ sơ`, `⚠ Thực thi → Chuyên viên`.
- **2. Nhập đơn:** `⚠ Lấy Số thứ tự hồ sơ`, `⚠ Lưu đơn – Hoàn tất`, `⚠ Thực thi → Lãnh đạo`.
- **3. Hoàn tất:** `⚠ Cập nhật dữ liệu pháp lý`, `⚠ Lưu kho hồ sơ quét`, `⚠ Kết ISO`, `⚠ Thực thi → Trả kết quả`, `⚠ Trả hồ sơ`.

Cách app giữ an toàn:
- **Chạy thử** (mặc định bật): app làm các bước thường, tới bước ⚠ đầu tiên của TB thì dừng **trước** khi bấm; TB thành `◇ Chạy thử xong`, cột Bước ghi «Dừng trước «…»».
- App ghi mốc `bam` ngay trước khi bấm, `xacnhan` khi trang xác nhận thành công.
- Nếu lỗi sau khi đã bấm → TB chuyển sang **⚠ Cần kiểm tra tay**. Lượt sau không tự chạy lại. Ngoại lệ: lỗi mà app biết chắc trang chưa lưu gì (cửa sổ đã đóng) thì không khoá — lượt sau làm lại bước đó.
- Giải quyết: kiểm tra VBDLIS, xác nhận xong bước đó, rồi bấm **«Đã kiểm»** (chuột phải dòng TB → «Đã kiểm — đánh dấu xong bước này»).

### Kết ISO

- Mặc định **«Tự Kết ISO»** bật (tab Cài đặt) → app tự bấm Kết ISO.
- Nếu bỏ tích «Tự Kết ISO»: app dừng TB ngay trước nút Kết ISO, TB giữ nguyên `◐ Đã chuyển LĐ` (không khoá, không tính lỗi) và ghi cảnh báo `W-KETISO-TAY`. Bạn Kết ISO tay trên VBDLIS rồi bấm **«▶ Chạy»** lại: app thấy ô «Đã xử lý» của Kết ISO đã tích nên bỏ qua, làm tiếp Chuyển tiếp → Trả kết quả → Trả hồ sơ. Không cần «Đã kiểm».

### Khi «⚠ Thực thi → Trả kết quả» bị khoá

App tự bấm bước này (không có hộp hỏi riêng). Nếu lỗi sau khi đã bấm, TB vào `⚠ Cần kiểm tra tay`. Mở VBDLIS kiểm: nếu hồ sơ đã sang «Trả kết quả» thì bấm «Đã kiểm» → TB về `◐ Đã chuyển LĐ`, app ghi mốc xác nhận và lượt sau **chỉ mở lại hồ sơ rồi `⚠ Trả hồ sơ`** (không làm lại các tác vụ hay Thực thi).

### Chạy lại lỗi kỹ thuật

Nút **«» Chạy lại lỗi kỹ thuật (n)»** hiện trên bảng khi có TB lỗi mã K- (timeout, không tìm thấy nút, trang tải lại…). Bấm để chạy lại riêng các TB đó (như tick các TB đó rồi bấm «▶ Chạy»). Trong lúc chạy, lỗi K-TIMEOUT, K-KHONGTHAY, K-TRANG-LAI, K-CUASO-SAI đã được app tự thử lại tối đa 2 lần trước khi báo lỗi.

### Xử lý lỗi

| Loại lỗi | Hành động |
|---|---|
| Cảnh báo W- | Ghi lại, chạy tiếp |
| Lỗi kỹ thuật K- (timeout…) | Thử lại tối đa 2 lần; nếu vẫn lỗi → TB `✗ Lỗi`, sang TB khác |
| Mất phiên S-DANGXUAT, Chrome sập K-CRASH | Dừng luồng; TB chưa có mốc → trả lại hàng đợi. TB đã có mốc `bam` chưa xác nhận → `✗ Lỗi`: kiểm VBDLIS trước khi chạy lại |
| 5 TB lỗi liên tiếp W-5TB-LIEN | Dừng luồng (cầu dao); xem chi tiết ở menu «Nâng cao → Cầu dao lỗi liên tiếp (W-5TB-LIEN)…» |
| ⚠ Cần kiểm tra tay | Người dùng kiểm, bấm «Đã kiểm» |

---

## Chế độ nhẹ

Bật ở **tab Cài đặt → «► Nâng cao» → ô tick «Chế độ nhẹ»**.
Có hiệu lực từ lần mở Chrome tiếp theo.

- Chrome mở với cờ `--blink-settings=imagesEnabled=false` (tắt ảnh).
- Mặc định chặn thêm: `*.png *.jpg *.jpeg *.gif *.webp *.bmp *.ico *.woff *.woff2 *.ttf *.otf *.eot *google-analytics.com* *googletagmanager.com*`.
- App tự bỏ mẫu nguy hiểm (`.js`, `.css`, `.json`, `.aspx`, `/api`...) — không làm hỏng form VBDLIS.
- Ô «Ẩn khối» (bộ chọn CSS): app chèn `display:none`, không xóa phần tử. Không nhận `body`, `html`, `*`.

---

## Chạy app

### Chạy file .exe

```powershell
dist\VbdlisAuto-BacLung.exe
```

Có thể kéo thả file `.xlsx` lên exe để nạp sẵn. Lần đầu mở mất vài giây (exe tự giải nén).
Windows SmartScreen có thể cảnh báo — bấm **More info → Run anyway**.

### Cài và chạy bằng Python

Python 3.11+, Google Chrome đã cài sẵn.

```powershell
pip install openpyxl selenium websocket-client sider-captcha-solver
```

```powershell
cd bac-lung\app_python
python -X utf8 -m vbdlis_auto
```

Nạp sẵn file khi mở:

```powershell
python -X utf8 -m vbdlis_auto "D:\duong\dan\file.xlsx"
```

### Bản all-in-one (1 file duy nhất)

```powershell
cd bac-lung\app_python
python -X utf8 vbdlis_auto_all_in_one.py
```

Không cần cài gói `vbdlis_auto`; toàn bộ mã nguồn các module nhúng sẵn trong file.

### Build lại file .exe

```powershell
cd bac-lung\app_python
.\build_exe.ps1
```

Cần `pip install pyinstaller openpyxl selenium`. File ra: `dist\VbdlisAuto-BacLung.exe`.

Để khởi động EXE nhanh hơn khi dùng hằng ngày, chạy `.\build_exe.ps1 -Fast`. Mở `dist\VbdlisAuto-BacLung\VbdlisAuto-BacLung.exe`. Giữ cả thư mục này khi chép sang máy khác để EXE dùng ngay các thư viện đã giải nén.

### Chạy kiểm thử

```powershell
cd bac-lung\app_python
python -X utf8 -m unittest -q
```

Hầu hết test không cần Chrome, không vào trang thật.

---

## Cấu trúc mã

Gói: `bac-lung/app_python/vbdlis_auto/`

| File | Vai trò |
|---|---|
| `ui.py` | Giao diện tkinter 4 bước; nguyên tắc «một việc – một chỗ» |
| `engine.py` | Bộ chạy nhiều luồng; hàng đợi TB dùng chung; DemoRunner và RealRunner |
| `np_lib.py` | Thư viện JS nghiệp vụ Bắc Lũng (Lưu kho nhiều Thông báo per thửa) |
| `chrome.py` | Mở Chrome, kiểm phiên, giải CAPTCHA slider (dùng `sider-captcha-solver` do người dùng viết), ẩn/hiện |
| `cdp.py` | Giao tiếp Chrome qua CDP (không chromedriver): đăng nhập tự động, HUD |
| `config.py` | Thư mục dữ liệu, Settings dataclass, hằng số nghiệp vụ Bắc Lũng |
| `excel_io.py` | Đọc .xlsx/.csv (ngang và dọc), xuất file kết quả |
| `parsing.py` | Tách và chuẩn hóa dữ liệu ô Excel |
| `validator.py` | Kiểm tra dữ liệu: ⛔ khóa Chạy, 🔧 tự chuẩn hóa, ⚠ cảnh báo |
| `scan_dir.py` | Gán thư mục PDF hồ sơ quét (`TB <số>`) cho từng TB |
| `sbn_match.py` | Dò Số biên nhận cho TB không có SBN (hồ sơ nhập từ máy khác) |
| `catalog.py` | Danh mục mã lỗi lúc chạy (K-, W-, S-, M-) |
| `state.py` | Tiến độ bền vững theo file Excel; mốc bam/xacnhan nút ⚠ |
| `models.py` | Kiểu dữ liệu dùng chung (trạng thái TB, hằng mức lỗi) |
| `tao_file_mau.py` | Tạo 2 file mẫu dữ liệu giả (`mau_dung.xlsx`, `mau_co_loi.xlsx`) |
| `__main__.py` | Điểm vào: gọi `ui.main()` |

File mẫu Excel và thư mục scan mẫu: `bac-lung/mau-excel/`.

### Dữ liệu trên máy

Thư mục gốc: `%LOCALAPPDATA%\VbdlisAuto\` (đổi bằng biến môi trường `VBDLIS_AUTO_HOME`).

| Thư mục con | Nội dung |
|---|---|
| `profiles\w1`, `w2`, … | Hồ sơ Chrome từng luồng (phiên đăng nhập) |
| `logs\` | File nhật ký |
| `anh-loi\` | Ảnh chụp màn hình khi lỗi |
| `state\` | Tiến độ từng file Excel (hash đường dẫn) |
| `settings.json` | Cài đặt app (không lưu mật khẩu, không lưu mã OTP) |
| `sao-luu\` | Bản sao lưu file Excel trước khi sửa (giữ 30 bản gần nhất cho mỗi file) |

---

## Điểm cần xác nhận trên trang thật

Các điểm sau chưa được kiểm chứng hoàn toàn trên trang VBDLIS thật — cần người dùng xác nhận khi chạy lần đầu:

1. **Cột «Tên giấy tờ» / «Mô tả» trên trang Lưu kho**: app điền giống nhau cho 2 cột. File kiểu 03/12/2026 → tên file bỏ `.pdf` (và `_signed`), vd `"KH 2959.07498.57.40-57.41.DDK"` / `"….TBXN"` (bản tách: tên của bản được đẩy). Kiểu đợt trước → `"Đơn đăng ký"` cho dòng DDK, `"TBT <tờ>_<thửa>"` cho dòng Thông báo thửa (TBXN dự phòng: `"Thông báo xác nhận kết quả đăng ký"`, hằng `TEN_DON` / `TEN_TBXN` ở đầu `engine.py`, dùng trong `scan_docs`). Cột **«Loại»** thì lấy từ 2 ô tab Cài đặt «Loại của dòng ĐƠN ĐĂNG KÝ» / «Loại của dòng THÔNG BÁO THỬA …» (`loai_hsq_don` / `loai_hsq_thong_bao`). Tên kiểu 03/12 dài tới ~196 ký tự: chưa biết ô «Tên giấy tờ» trên trang có giới hạn độ dài không — nếu trang cắt bớt thì app dừng ở dòng đó, trước khi bấm «Cập nhật»: ô Tên giấy tờ không giữ đủ tên thì dừng ngay; 20 giây sau «Lưu» chưa thấy dòng đúng tên trong Danh sách tập tin thì app tự làm lại bước Lưu kho tối đa 2 lần rồi mới dừng. App đóng cửa sổ con, TB thành ✗ Lỗi (không khoá) – chạy lại vẫn gặp, cần sửa app. Hồ sơ đã Lưu kho bằng tên cũ trước khi đổi app thì tên trên trang khác tên app chờ: kiểm tay trước khi chạy lại giai đoạn 3.
2. **Tên mục hồ sơ quét**: app chọn mục «Thông báo xác nhận kết quả đăng ký» cho dòng TBXN (fallback). Cần xác nhận tên mục này còn đúng với quy trình Bắc Lũng v44.
3. **Cách đặt tên file TBT**: app bỏ dấu, đổi mọi ký tự không phải chữ / số thành khoảng trắng, rồi nhận dạng `… <tờ> <thửa> TB …` (vd. `CHUACOGIAY_07498_12_345-TB_signed.pdf`) hoặc `TBT <tờ> <thửa> …` (vd. `TBT 12_345.pdf`) — `parsing._TBT_RE` / `_TBT2_RE`. Tên kiểu 03/12 nhận đúng mẫu `KH 2959.<5 số>.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK|TBXN[_signed].pdf` (`parsing._KH_RE`); tên thêm đuôi khác (vd `… (1).pdf`) thì không phải file `KH …`. Nếu máy quét đặt tên theo mẫu khác thì cần thêm mẫu vào `parsing.py`.
4. **Cột «Tên giấy tờ» phân biệt dòng cùng loại**: JS `HT_lkFile` dùng trường «Mô tả» bằng với «Tên giấy tờ» để phân biệt các dòng Thông báo cùng loại trên trang. Cần kiểm tra VBDLIS có cho phép hai dòng cùng Tên giấy tờ hay không.
