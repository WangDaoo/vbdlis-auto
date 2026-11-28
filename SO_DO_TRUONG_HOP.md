# SƠ ĐỒ CÂY CÁC TRƯỜNG HỢP NHẬP LIỆU VBDLIS

> **Nguồn:** repo ThucTap · tiện ích Chrome "VBDLIS Điền Nhanh" v1.21.35  
> **Ngày tổng hợp:** 26/11/2026  
> **Đối tượng:** Cán bộ địa chính, không phải lập trình viên  
> **Lưu ý:** Không chứa dữ liệu cá nhân thật. Chỉ mô tả trường hợp, không ví dụ cụ thể.

---

## Chú giải ký hiệu

| Ký hiệu | Nghĩa | Hành động của tiện ích |
|---------|-------|------------------------|
| ⛔ | **Chặn** | Dừng hoàn toàn, không làm gì tiếp |
| 🔧 | **Tự sửa** | Tự xử lý, không cần người can thiệp |
| ⚠ | **Cảnh báo** | Ghi nhận, hiện dòng vàng, tiếp tục chạy |
| 🔔 | **Dừng + ting chờ người** | Dừng, phát âm thanh, chờ bạn xem và bấm tiếp |
| 🔁 | **Thử lại** | Tự thử lại tối đa N lần rồi mới dừng |
| ⏭ | **Bỏ qua** | Bỏ qua mục này, làm mục tiếp theo |
| ↪ | **Rẽ nhánh** | Đi theo luồng khác (không dừng) |
| ❓ | **Hỏi người dùng** | Hiện nút xác nhận, chờ bạn bấm |
| ✅ | **Bình thường** | Luồng bình thường, không cần can thiệp |

---

## Cây tổng — Quy trình 1 TB từ đầu đến xong

```mermaid
flowchart TD
    A["Excel/CSV đầu vào"] --> B["Kiểm tra dữ liệu đầu vào"]
    B -->|"lỗi định dạng / thiếu cột"| B1["⛔ Báo lỗi, dừng nạp"]
    B -->|"dữ liệu OK"| C["Bước 1: Tiếp nhận hồ sơ<br/>(Lưu hồ sơ)"]
    C -->|"thiếu số BN / tên / địa chỉ"| C0["⛔ Chặn trước khi lưu"]
    C -->|"TB đã tiếp nhận trước đó"| C2["↪ Không tiếp nhận lại: sang Xử lý công việc,<br/>tìm hồ sơ theo số BN rồi làm tiếp<br/>(muốn tiếp nhận lại → ❓ nút «Vẫn tiếp nhận»)"]
    C -->|"tiếp nhận lần đầu"| D["Bước 2: Chuyển tiếp CV<br/>(Chuyên viên)"]
    D -->|"chưa đặt tên tài khoản"| D1["⛔ Dừng — thiếu cài đặt"]
    D -->|"không thấy dòng tài khoản đúng"| D2["🔔 Dừng + ting"]
    D -->|"OK"| E["Bước 3: Nhập đơn đăng ký<br/>(Lưu thông tin đăng ký / Hoàn tất)"]
    E --> E1["3a: Nhập Chủ sử dụng"]
    E --> E2["3b: Nhập Thửa đất"]
    E --> E3["3c: Lưu và Hoàn tất đơn"]
    E1 -->|"thiếu họ tên"| E1a["⛔ Chặn trước Lưu"]
    E1 -->|"GTTT trùng"| E1b["🔔 Dừng + ting chờ xác nhận"]
    E1 -->|"đủ dữ liệu"| E2
    E2 -->|"thiếu số tờ / số thửa"| E2a["⏭ Bỏ qua thửa đó"]
    E2 -->|"thửa đã tồn tại trên VBDLIS"| E2b["🔔 Dừng + ting chờ bạn"]
    E2 -->|"diện tích thiếu / sai"| E2c["⚠ Hiện nhắc, bạn điền tay"]
    E2 -->|"đủ dữ liệu"| E3
    E3 -->|"ô bắt buộc trống / lệch"| E3a["🔔 Dừng trước Lưu"]
    E3 -->|"OK"| F["Bước 4: Chuyển lãnh đạo<br/>(Thực thi chuyển)"]
    F -->|"chưa thấy dòng lãnh đạo đúng"| F1["🔔 Dừng + ting"]
    F -->|"OK"| G["Bước 5: Quy trình 5 tác vụ"]
    G --> G1["Tác vụ 1: Nhập đăng ký"]
    G --> G2["Tác vụ 2–3: Cập nhật pháp lý"]
    G --> G3["Lưu kho hồ sơ quét<br/>(DDK + TBXN)"]
    G --> G4["Kết ISO<br/>(bật/tắt tuỳ cài đặt)"]
    G4 --> G5["Trả hồ sơ / Trả kết quả"]
    G5 -->|"OK"| H["✅ TB Xong — sang TB tiếp theo"]
    G5 -->|"hộp hỏi lạ / lỗi"| G6["🔔 Dừng + ting"]
    G3 -->|"file scan thiếu / sai tên"| G3a["🔔 Dừng + ting chờ gán file"]
    C -->|"đã qua bước 2 trở đi"| I["Tìm hồ sơ trong<br/>Danh sách thụ lý"]
    I -->|"không thấy hồ sơ"| I1["↪ Suy ra Xong / bỏ qua"]
    I -->|"thấy hồ sơ"| G
    G5 -->|"optSangTB BẬT"| H
    E -->|"Vai trò Lãnh đạo"| LD["Vai trò Lãnh đạo<br/>(ký duyệt → chuyển bước 4)"]
    LD -->|"cài đặt lỗi"| LD1["⛔ ldBlockErr"]
    LD -->|"OK"| LD2["🔧 Ký duyệt + chuyển bước 4"]
    LD2 --> H
```

---

## Giai đoạn 1 — Đầu vào CSV/Excel

### 1.1 Cấu trúc file

```
Đầu vào CSV/Excel
├── Cột thiếu (soBienNhan, hoTen, diaChi, soThua, soTo, dienTich)
│   └── ⛔ Báo tên cột thiếu, dừng nạp toàn bộ
├── File rỗng (0 dòng dữ liệu)
│   └── ⛔ Dừng, hiện thông báo "chưa có dữ liệu"
├── Sai encoding (không đọc được tiếng Việt)
│   └── ⛔ Hiện lỗi đọc file, dừng
├── Nhiều sheet — sheet đầu tiên được dùng
│   └── 🔧 Tự lấy sheet đầu, không hỏi
└── Dòng header sai vị trí (không phải dòng 1)
    └── ⛔ Không nhận ra cột, dừng nạp
```

### 1.2 Trường soBienNhan (số biên nhận)

```
soBienNhan
├── Trống / thiếu hoàn toàn, nhưng tất cả thửa có số tờ + số thửa
│   └── 🔧 Tự tạo soBienNhan theo mẫu KH 2959.07777.tờ.thửa (panel.js:7857–7859)
├── Trống / thiếu hoàn toàn và không thể tự tạo
│   └── ⛔ Chặn trước Lưu hồ sơ (panel.js:2980)
├── Trùng với TB khác trong cùng file
│   └── ⚠ Hiện "⚠ trùng thửa với TB …" (dupMap — panel.js:533)
├── Định dạng không chuẩn (khoảng trắng thừa)
│   └── 🔧 Trim tự động trước khi so sánh
├── Số BN khớp dữ liệu nhưng mã đơn VBDLIS khác
│   └── ⚠ Nhắc "Mã đơn khác số biên nhận" trong trạng thái bước; 🤖 không tự Lưu chủ (trừ khi bật chế độ AUTO) (panel.js:3268)
├── Cùng TB nhưng ô cấp TB (soBienNhan, phuongXa, quyTrinh…) ghi khác nhau ở nhiều hàng
│   └── ⚠ Nhắc "ghi khác nhau ở nhiều hàng — lấy hàng đầu" trong báo cáo nạp (panel.js:7703–7704)
└── Nạp lại Excel cho TB đã tiếp nhận nhưng số BN hoặc tập thửa đổi
    └── ⚠ Nhắc "đã tiếp nhận — file đổi số BN / thửa — kiểm tra hồ sơ" (panel.js:8071–8073)
```

### 1.3 Trường người nộp (nguoiNop)

```
nguoiNop
├── File Excel không có hàng Người nộp (không có dòng kiểu n)
│   └── 🔧 Lấy hoTen + soGiayTo + diaChi từ chủ thứ nhất làm nguoiNop; ghi note (panel.js:7754–7756)
├── hoTen trống
│   └── ⛔ Báo "thiếu tên người nộp" trước Lưu hồ sơ (panel.js:2981)
├── soGiayTo trống, có chủ cùng họ tên
│   └── 🔧 Lấy số giấy tờ từ chủ cùng họ tên; ghi note (panel.js:7827–7831)
├── diaChi trống, chủ thứ nhất có địa chỉ
│   └── 🔧 Lấy địa chỉ từ chủ 1 điền vào nguoiNop (panel.js:7823–7825)
├── diaChi trống và không có chủ nào có địa chỉ
│   └── ⛔ Báo "thiếu địa chỉ người nộp" trước Lưu hồ sơ (panel.js:2982)
├── diaChiTaiSan trống
│   └── 🔧 Tự lấy từ diaChi của thửa đầu tiên có địa chỉ (panel.js:7834–7838)
└── File chỉ có hàng Người nộp, không có hàng chủ hoặc thửa
    └── ⚠ Nhắc "TB này không còn chủ / thửa (thiếu hàng thì sửa file cho đủ)" (panel.js:8065–8068)
```

### 1.4 Trường diện tích (dienTich) — hàm normArea

```
dienTich
├── Trống / null
│   └── ⚠ Hiện "thiếu diện tích — bạn điền tay" (normArea — panel.js:2374)
├── Có đơn vị m² hoặc m2 kèm theo số (vd. "56.5 m²")
│   └── 🔧 normArea tự bỏ đơn vị trước khi chuyển đổi (panel.js:2261)
├── Dạng vỏ CSV ='56.5' (Excel wrap để tránh đổi thành số)
│   └── 🔧 normArea tự bỏ vỏ ="…" trước khi xử lý (panel.js:2260)
├── Chứa dấu phẩy thay dấu chấm (vd. "123,45")
│   └── 🔧 normArea tự đổi sang "123.45" (panel.js:2265)
├── Chứa cả phẩy và chấm — mơ hồ (vd. "1.234,56")
│   └── 🔧 normArea suy ra dấu phân thập phân, chuyển đổi
├── Dạng "1.234" (chấm, đúng 3 chữ số sau) — mơ hồ hàng nghìn hay thập phân
│   └── ⛔ normArea trả lỗi "không rõ dấu chấm", nhắc sửa tay; không auto-fix (panel.js:2263)
├── Dạng "1,234" (phẩy, đúng 3 chữ số sau) — mơ hồ hàng nghìn hay thập phân
│   └── ⛔ normArea trả lỗi "không rõ dấu phẩy", nhắc sửa tay; không auto-fix (panel.js:2267)
├── Âm hoặc = 0
│   └── ⚠ Hiện nhắc, bạn điền tay
├── dienTich ≠ dienTichPL (diện tích pháp lý khác)
│   └── ✅ Điền cả hai giá trị bình thường; không so sánh, không cảnh báo
└── Giá trị hợp lệ
    └── ✅ Tiếp tục
```

### 1.5 Trường chủ sử dụng (nguoiSuDung)

```
nguoiSuDung
├── Mảng rỗng (không có chủ nào)
│   └── ⛔ Báo "thiếu họ tên" trước nhập đơn (panel.js:3424)
├── hoTen trống ở một chủ
│   └── ⛔ Báo "chủ N: thiếu họ tên" (panel.js:3424)
├── soGiayTo trống (không có CCCD/CMND)
│   └── ⚠ Vẫn điền, dùng hoTen làm khóa nhận dạng (panel.js:201)
├── soGiayTo bị Excel đổi thành dạng số mũ (vd. 2.4E+11)
│   └── ⛔ Ghi lỗi vào bad, nhắc định dạng cột thành Văn bản rồi nhập lại; không tự sửa (panel.js:7608–7610)
├── soGiayTo CCCD dài 11 chữ số (Excel bỏ mất số 0 đứng đầu)
│   └── 🔧 Tự thêm số 0 vào đầu, ghi note (panel.js:7613–7616)
├── soGiayTo là số quy ước 12 chữ số (xem panel.js:7623) (quy ước thay cho chủ chỉ có CMND cũ)
│   └── 🔧 Bỏ qua toàn bộ kiểm tra CCCD (không suy năm sinh / giới tính từ số này) (panel.js:7623, 7787)
├── soGiayTo CCCD 12 số lệch năm sinh so với trường namSinh
│   └── ⚠ Nhắc lệch trong báo cáo nạp; không chặn (panel.js:7630)
├── soGiayTo CCCD 12 số lệch giới tính so với trường gioiTinh
│   └── ⚠ Nhắc lệch trong báo cáo nạp; không chặn (panel.js:7632)
├── soGiayTo dài 9 số → CMND cũ
│   └── ✅ Điền bình thường
├── soGiayTo dài 12 số → CCCD mới
│   └── ✅ Điền bình thường
├── soGiayTo định dạng khác (< 9 hoặc > 12 chữ số)
│   └── ⚠ Điền nguyên bản, hiện nhắc kiểm tra
├── loaiGiayTo nhập tắt (cc, cccd, cmnd, can cuoc…)
│   └── 🔧 Tự map sang tên đầy đủ theo bảng LOAI_TAT (panel.js:7797–7798)
├── loaiGiayTo trống, soGiayTo dài 12 chữ số
│   └── 🔧 Tự đặt loaiGiayTo = "Căn cước công dân" (panel.js:7800–7803)
├── loaiGiayTo trống, soGiayTo dài 9 chữ số
│   └── 🔧 Tự đặt loaiGiayTo = "Chứng minh nhân dân" (panel.js:7800–7803)
├── noiCap trống, loaiGiayTo là "Căn cước công dân"
│   └── 🔧 Tự điền "Cục Cảnh sát Quản lý hành chính về TTXH" (panel.js:7804–7806)
├── noiCap trống, loaiGiayTo là "Căn cước" (thẻ chip mới)
│   └── 🔧 Tự điền "Bộ Công an" (panel.js:7804–7806)
├── namSinh không phải 4 chữ số (vd. "1990.0", "75", "abc")
│   └── ⛔ Ghi lỗi vào bad khi nạp Excel; giá trị giữ nguyên (panel.js:7727–7728)
├── namSinh trống, ngaySinh có đuôi 4 chữ số (vd. "12/05/1975")
│   └── 🔧 Tự trích 4 chữ số cuối của ngaySinh làm namSinh (panel.js:2294, 7629)
├── namSinh trống, có soGiayTo CCCD 12 số hợp lệ
│   └── 🔧 Tự suy năm sinh từ CCCD (vị trí 4–6 mã hóa năm) (panel.js:7810–7812)
├── gioiTinh trống, có soGiayTo CCCD 12 số hợp lệ
│   └── 🔧 Tự suy giới tính từ CCCD (bit giới tính ở chữ số thứ 4) (panel.js:7810–7812)
├── gioiTinh lệch với giới tính suy từ CCCD
│   └── ⚠ Nhắc lệch trong báo cáo nạp; không chặn (panel.js:7632)
└── Dữ liệu đủ
    └── ✅ Tiếp tục
```

### 1.6 Trường thửa đất (thua)

```
thua (mảng các thửa)
├── soThua trống
│   └── ⏭ Bỏ qua thửa đó, hiện "thiếu số thửa" (panel.js:2372)
├── soTo trống
│   └── ⏭ Bỏ qua thửa đó, hiện "thiếu số tờ" (panel.js:2373)
├── diaChi thửa trống
│   └── 🔧 Tự điền diaChiTaiSan vào t.diaChi qua autoFill; không hiện cảnh báo (panel.js:7843–7844)
├── mucDich trống (mục đích sử dụng)
│   └── ⚠ Hiện "dữ liệu thiếu — chọn tay" (panel.js:2892)
├── mdsd nhập chữ thường (vd. "luc", "bhk")
│   └── 🔧 Tự đổi hoa toàn bộ mã MĐSD (panel.js:7842)
├── mdsd là ONT, ONT+CLN, CLN+ONT, ONT/CLN (đất ở nông thôn tại phường)
│   └── 🔧 Tự chuyển thành ODT khi điền lên VBDLIS (panel.js:2335–2340)
├── thoiHan — đất ở (isDatO = ONT/ODT), thoiHan trống hoặc bằng DEFAULT_THOI_HAN
│   └── 🔧 Tự đặt thành "Lâu dài" (panel.js:2356–2359)
├── thoiHan — đất ở, giá trị trong dữ liệu khác "Lâu dài"
│   └── ⚠ Nhắc "đất ở: Thời hạn sẽ nhập Lâu dài" trong bảng xem trước nạp (panel.js:7938)
├── nguonGoc — đất ở (isDatO), nguonGoc trống hoặc bằng DEFAULT_NGUON_GOC
│   └── 🔧 Tự đặt "Công nhận QSDĐ như giao đất có thu tiền sử dụng đất" (panel.js:2350–2353)
├── nguonGoc — đất ở, giá trị trong dữ liệu khác "có thu tiền"
│   └── ⚠ Nhắc "đất ở: Nguồn gốc sẽ nhập có thu tiền sử dụng đất" (panel.js:7937)
├── Thửa trùng với TB khác (dupMap)
│   └── ⚠ Hiện "⚠ Trùng thửa với TB …" (panel.js:2089)
└── Dữ liệu đủ
    └── ✅ Tiếp tục
```

---

## Giai đoạn 2 — Dữ liệu chung & trạng thái TB

```
Dữ liệu chung TB
├── TB chưa có dữ liệu nào (S.data rỗng)
│   └── ⛔ Hiện "chưa có dữ liệu" (panel.js:2626)
├── Chưa đặt tên tài khoản trong cài đặt
│   └── ⛔ Hiện "sai / chưa đặt tài khoản" (panel.js:2626)
├── Ghi chú (ghiChu) không rỗng trên TB
│   └── ⚠ Hiện "⚠ Ghi chú: …" trên dòng trạng thái (panel.js:3342)
├── TB có trạng thái "⏸ Tạm hoãn"
│   └── 🔔 Dừng + ting, hiện nút "Bỏ tạm hoãn" (panel.js:3329)
├── 5 TB liên tiếp đều bị vướng (NS_MAX = 5)
│   └── ⛔ Tự tắt 🤖 Tự động, kêu ting (panel.js:7263, 15163)
├── TB đã tiếp nhận trước đó (stage.tn có giá trị)
│   └── ❓ Cảnh báo sẽ tạo hồ sơ TRÙNG, hiện nút "Vẫn tiếp nhận" (panel.js:6668)
├── TB đã Hoàn tất đơn (stage.don có giá trị)
│   └── ↪ Bỏ qua nhập đơn, chỉ đóng cửa sổ (panel.js:3414)
├── Mã đơn VBDLIS khớp TB khác (không phải TB đang chọn)
│   └── ⛔ Dừng, không thêm/lưu gì (panel.js:3257)
├── Mã đơn không khớp hẳn TB nào
│   └── ❓ Hỏi xác nhận hoặc tự suy TB có nhiều thửa chung nhất (panel.js:3263)
├── Nhiều TB cùng khớp mã đơn
│   └── ❓ Hỏi chọn TB đúng (panel.js:3261)
├── TB suy ra "Xong" (không còn trong Danh sách thụ lý)
│   └── ↪ Đánh dấu stage=xong, sang TB tiếp (panel.js:313)
└── Tiện ích vừa tải lại (extension reload)
    └── ⛔ Dừng 🤖 Tự động, bạn bật lại (panel.js:2626)
```

```mermaid
flowchart TD
    TB["TB được chọn"] --> ACC["accBad() — kiểm tra tài khoản DS"]
    ACC -->|"tài khoản đăng nhập ≠ tài khoản CV cài đặt"| EA["⛔ Dừng — DS của người khác (panel.js:12416)"]
    ACC -->|"OK"| NODATA["Kiểm tra tb ≠ null (panel.js:6588)"]
    NODATA -->|"rỗng dữ liệu"| E1["⛔ Chưa có dữ liệu"]
    NODATA -->|"OK"| G["gateTb() kiểm tra"]
    G -->|"tạm hoãn"| E3["🔔 Hiện nút Bỏ tạm hoãn"]
    G -->|"ghi chú có nội dung"| W1["⚠ Hiện ghi chú, chạy tiếp"]
    G -->|"trùng thửa TB khác"| W2["⚠ Hiện cảnh báo trùng, chạy tiếp"]
    G -->|"OK"| OK["✅ Chạy bước tiếp theo"]
```

---

## Giai đoạn 3 — Bước 1: Tiếp nhận hồ sơ

```
Bước 1: Tiếp nhận hồ sơ (Lưu hồ sơ)
├── Tài khoản đang đăng nhập ≠ tài khoản chuyên viên trong cài đặt
│   └── ⛔ Dừng, nhắc sửa ô Chuyên viên ở tab Biên nhận (checkMe — panel.js:4393–4396)
├── Điều kiện đầu vào thiếu
│   ├── Thiếu số biên nhận
│   │   └── ⛔ Chặn trước Lưu hồ sơ (panel.js:2980)
│   ├── Thiếu tên người nộp
│   │   └── ⛔ Chặn (panel.js:2981)
│   └── Thiếu địa chỉ người nộp
│       └── ⛔ Chặn (panel.js:2982)
├── soGiayTo người nộp trống khi mở màn hình Lưu hồ sơ
│   └── ⚠ Hiện nhắc "dữ liệu chưa có số giấy tờ người nộp — bạn điền tay ô đó"; không chặn (panel.js:6618, 6682)
├── Số biên nhận đã được sử dụng cho hồ sơ khác (SBN_USED)
│   └── 🔧 Tự đồng ý hộp; ghi stage.tn + daDung; nếu còn TB chưa làm → tải lại trang và tiếp nhận TB tiếp theo (panel.js:7143–7169)
├── TB đã tiếp nhận (stage.tn đã có)
│   └── ❓ Cảnh báo sẽ tạo hồ sơ TRÙNG, hiện nút "Vẫn tiếp nhận" (panel.js:6668)
├── Tiếp nhận lần đầu
│   ├── Tìm thấy màn hình "Lưu hồ sơ"
│   │   ├── Điền đủ ô — ✅ Bấm Lưu hồ sơ
│   │   ├── Ô bắt buộc (Phường/Xã, Quy trình, Số BN, Người nộp) trống/lệch
│   │   │   └── ⛔ Dừng trước Lưu hồ sơ (panel.js:954)
│   │   └── Hộp xác nhận sau Lưu
│   │       ├── Hộp đã biết → 🔧 Tự đồng ý
│   │       └── Hộp lạ → 🔔 Dừng + ting
│   ├── Không tìm thấy màn hình (sai trang)
│   │   └── 🔔 Dừng + ting, nhắc mở "Xử lý hồ sơ"
│   └── Đã bấm Lưu hồ sơ nhưng chưa thấy báo xác nhận
│       └── ⚠ Hiện "đã bấm Lưu hồ sơ, chưa thấy báo" (panel.js:2025)
└── Sau khi lưu xong
    └── ✅ Ghi stage.tn, chuyển sang Bước 2
```

---

## Giai đoạn 4 — Bước 2: Chuyển tiếp Chuyên viên

```
Bước 2: Chuyển tiếp cho Chuyên viên
├── Chưa đặt tên tài khoản trong cài đặt
│   └── ⛔ Dừng hoàn toàn (panel.js:818)
├── Không thấy dòng "Chuyên viên" đúng tên tài khoản
│   └── 🔔 Dừng + ting (panel.js:818)
├── Thấy 2+ dòng cùng tên tài khoản
│   └── 🔔 Dừng + ting (panel.js:818)
├── Bước nhận khác với cài đặt (không phải "2. Chuyên viên")
│   └── 🔔 Dừng + ting (panel.js:818)
├── Tìm thấy đúng 1 dòng, bước đúng
│   ├── Chạy thử (thuThucThi) bật — 🔔 Dừng trước khi bấm Thực thi, bạn tự bấm (panel.js:4583–4615)
│   ├── Bấm Chuyển tiếp → hộp đã biết → 🔧 Tự đồng ý
│   ├── Bấm Chuyển tiếp → hộp lạ → 🔔 Dừng + ting
│   └── Thực thi thành công → ✅ Ghi stage.cv
├── Đã bấm Thực thi, chưa xác nhận (dấu "đang chuyển")
│   └── ⚠ Hiện dòng "dấu đang chuyển" (panel.js:304)
└── Sau chuyển tiếp xong
    └── ✅ Vào Xử lý hồ sơ → Nhập đơn
```

---

## Giai đoạn 5 — Bước 3a: Nhập Chủ sử dụng

```
Nhập Chủ sử dụng
├── Mảng chủ rỗng
│   └── ⛔ Dừng trước nhập đơn (panel.js:3424)
├── Một chủ thiếu họ tên
│   └── ⛔ Báo "chủ N: thiếu họ tên" (panel.js:3424)
├── autoFill chạy trước khi mở cửa sổ chủ (loaiGiayTo / noiCap / namSinh / gioiTinh suy từ CCCD — panel.js:7797–7812)
│   └── 🔧 Tự điền; chỉ khi CCCD không đọc được mới vào nhánh "thiếu dữ liệu — chọn tay"
├── Chủ trong đơn VBDLIS không có trong dữ liệu TB (phiếu đối chiếu)
│   └── ⚠ Nhắc "Không có trong dữ liệu TB" trong phiếu đối chiếu (panel.js:2918–2921)
├── Chủ bị thêm 2 lần vào đơn (do bấm Lưu 2 lần)
│   └── ⚠ Hiện "Trùng trong đơn N lần" trong phiếu đối chiếu (panel.js:2902–2914)
├── Cửa sổ chủ mở ra
│   ├── VBDLIS đang hiển thị "Ông/Bà" (gender = unset — trang chưa chọn giới tính)
│   │   └── ⚠ Đánh dấu bad khi đối chiếu đơn; không tự chọn (panel.js:2871–2873)
│   ├── Giới tính thiếu trong dữ liệu (sau autoFill, CCCD không đọc được giới tính)
│   │   └── ⚠ Hiện "dữ liệu thiếu — chọn tay" (panel.js:2872)
│   ├── Tất cả ô khớp dữ liệu (tự động bật)
│   │   └── 🔧 Tự bấm Lưu cửa sổ chủ (panel.js:809)
│   ├── Thiếu dữ liệu / ô chưa điền được
│   │   └── 🔔 Dừng + ting chờ bạn điền tay (panel.js:3634)
│   ├── Mẫu tab Trường bỏ tích ô bắt buộc (trang đang trống/lệch)
│   │   └── 🔔 Dừng trước Lưu, nhắc điền tay (panel.js:3616)
│   ├── Trang hỏi "Giấy tờ tùy thân đã tồn tại…"
│   │   └── 🔔 Dừng + ting chờ xác nhận (panel.js:809)
│   ├── Đã bấm Lưu nhưng cửa sổ chưa đóng (trang báo lỗi/thiếu ô)
│   │   └── 🔔 Dừng + ting, nhắc bạn tự bấm Lưu (panel.js:3710)
│   ├── Sau nút mẫu, cửa sổ chủ không còn trên cùng
│   │   └── ⛔ Dừng, không ghi bỏ qua (panel.js:3590)
│   └── Lưu thành công
│       └── ✅ Sang chủ tiếp hoặc sang Thửa
└── Nhập hết chủ
    └── ✅ Tiếp tục sang Thửa đất
```

```mermaid
flowchart TD
    ChuStart["Bắt đầu nhập Chủ"] --> CheckList["Kiểm tra mảng chủ"]
    CheckList -->|"mảng rỗng"| E1["⛔ Thiếu họ tên"]
    CheckList -->|"có chủ"| Loop["Từng chủ"]
    Loop -->|"chưa nhập"| AF["🔧 autoFill<br/>(loaiGiayTo/noiCap/namSinh/gioiTinh từ CCCD)"]
    AF --> Open["Mở cửa sổ chủ"]
    Open -->|"gender unset (Ông/Bà)"| GU["⚠ Đánh dấu bad"]
    Open -->|"thiếu giới tính (CCCD không đọc được)"| Gap["⚠ Chọn tay"]
    Open -->|"tất cả khớp + tự động bật"| AutoSave["🔧 Tự bấm Lưu"]
    Open -->|"thiếu dữ liệu / ô lệch"| Hold["🔔 Dừng + ting"]
    Open -->|"GTTT trùng"| AskDup["🔔 Dừng chờ xác nhận"]
    GU --> NextChu["Sang chủ tiếp"]
    AutoSave -->|"cửa sổ đóng"| NextChu
    Hold -->|"bạn điền tay xong, bấm Lưu"| NextChu
    AskDup -->|"bạn xác nhận"| NextChu
    NextChu -->|"hết chủ"| Done["✅ Sang Thửa đất"]
```

---

## Giai đoạn 6 — Bước 3b: Nhập Thửa đất

```
Nhập Thửa đất
├── Thửa thiếu số tờ hoặc số thửa
│   └── ⏭ Bỏ qua thửa đó, hiện nhắc (panel.js:3428)
├── Thửa đã được đánh dấu "bỏ qua" (boQua / skipMap)
│   └── ⏭ Bỏ qua, không mở lại (panel.js:3477)
├── Thửa trong đơn VBDLIS không có trong dữ liệu TB (phiếu đối chiếu)
│   └── ⚠ Nhắc "Không có trong dữ liệu TB" trong phiếu đối chiếu (panel.js:2917)
├── Thửa bị thêm 2 lần vào đơn (do bấm Lưu 2 lần)
│   └── ⚠ Hiện "Trùng trong đơn N lần" trong phiếu đối chiếu (panel.js:2902–2914)
├── Cửa sổ thửa mở ra
│   ├── Thiếu diện tích
│   │   └── ⚠ Hiện nhắc "thiếu diện tích — bạn điền tay" (panel.js:2991)
│   ├── Diện tích định dạng mơ hồ — normArea trả lỗi
│   │   └── ⛔ Thửa đó không điền được, loại khỏi danh sách tự động; cần điền tay (panel.js:7094–7097)
│   ├── Thiếu mục đích sử dụng
│   │   └── ⚠ Hiện "dữ liệu thiếu — chọn tay" (panel.js:2892)
│   ├── Tất cả ô khớp, tự động bật
│   │   └── 🔧 Tự bấm Lưu cửa sổ thửa
│   ├── Thiếu dữ liệu / ô lệch
│   │   └── 🔔 Dừng + ting chờ bạn (panel.js:3634)
│   ├── Trang hỏi "Thửa đất đã tồn tại…"
│   │   ├── Lần chạy 🤖: hiện hộp hỏi, chờ bạn trả lời (panel.js:3655)
│   │   └── Chờ quá 20 phút → ⛔ Dừng (panel.js:3655)
│   ├── Bấm Lưu nhưng cửa sổ chưa đóng
│   │   └── 🔔 Dừng + ting, nhắc bạn tự bấm Lưu (panel.js:3710)
│   └── Lưu thành công
│       └── ✅ Sang thửa tiếp
├── Bỏ qua một số thửa → ghi log "bỏ qua N thửa thiếu số tờ/thửa"
│   └── ⚠ Hiện nhắc (panel.js:3442)
└── Nhập hết thửa
    └── ✅ Tiếp tục sang Lưu/Hoàn tất
```

```mermaid
flowchart TD
    ThuaStart["Bắt đầu nhập Thửa"] --> Loop["Từng thửa"]
    Loop -->|"thiếu số tờ/thửa"| Skip["⏭ Bỏ qua thửa này"]
    Loop -->|"đã đánh dấu bỏ qua"| Skip
    Loop -->|"chưa nhập"| Open["Mở cửa sổ thửa"]
    Open -->|"thiếu diện tích"| Gap1["⚠ Nhắc điền tay"]
    Open -->|"normArea lỗi (định dạng mơ hồ)"| NormErr["⛔ Loại khỏi danh sách tự động"]
    Open -->|"thiếu mục đích"| Gap2["⚠ Nhắc điền tay"]
    Open -->|"đủ dữ liệu + tự động"| AutoSave["🔧 Tự bấm Lưu"]
    Open -->|"trang hỏi thửa trùng"| AskTon["🔔 Chờ xác nhận"]
    Open -->|"ô lệch / lỗi"| Hold["🔔 Dừng + ting"]
    AutoSave -->|"đóng"| NextThua["Sang thửa tiếp"]
    Hold -->|"bạn xử lý xong"| NextThua
    AskTon -->|"bạn xác nhận bỏ qua"| Mark["Ghi boQua"]
    Mark --> NextThua
    NextThua -->|"hết thửa"| Done["✅ Sang Lưu / Hoàn tất"]
```

---

## Giai đoạn 7 — Bước 3c: Lưu thông tin đăng ký & Hoàn tất

```
Lưu thông tin đăng ký / Hoàn tất
├── Ô bắt buộc trống / khác dữ liệu TB
│   └── 🔔 Dừng trước Lưu, nhắc bạn (panel.js:954)
├── Ô bắt buộc bị bỏ tích ở mẫu, trang đang trống/lệch
│   └── ⚠ Hiện "⚠ ô bắt buộc bỏ tích mà trống/khác" (panel.js:1781)
├── Số ô lệch (bad > 0)
│   └── ⚠ Hiện "⚠ lệch N ô" (panel.js:2029)
├── Bấm "Lưu thông tin đăng ký" thành công
│   └── ✅ Tiếp tục sang "Hoàn tất"
├── Hộp hỏi "Cập nhật địa chỉ tài sản" xuất hiện sau khi lưu thửa
│   └── 🔧 Tự đồng ý nếu hộp đã biết (AUTO_DIALOGS — panel.js:3135)
├── Bấm "Hoàn tất"
│   ├── Hộp xác nhận đã biết → 🔧 Tự đồng ý
│   ├── Hộp xác nhận lạ → 🔔 Dừng + ting
│   └── Thành công → ✅ Ghi stage.don
├── Đã bấm Hoàn tất, chưa thấy báo
│   └── ⚠ Hiện "đã bấm Hoàn tất, chưa thấy báo" (panel.js:2026)
├── Chưa chắc hồ sơ đang mở là của TB đang chọn
│   ├── 🤖 bật → ⚠ Vẫn Lưu, hiện dòng cảnh báo (panel.js:3185)
│   └── 🤖 tắt → không tự Lưu, chờ bạn Enter
└── Sau Hoàn tất
    └── ✅ Chuyển sang Bước 4 (Lãnh đạo)
```

---

## Giai đoạn 8 — Bước 4: Chuyển lãnh đạo

```
Chuyển lãnh đạo (Thực thi chuyển)
├── Chưa đặt tên tài khoản lãnh đạo
│   └── ⛔ Dừng (panel.js:818)
├── Không thấy dòng lãnh đạo đúng tên
│   └── 🔔 Dừng + ting (panel.js:818)
├── Thấy 2+ dòng lãnh đạo cùng tên
│   └── 🔔 Dừng + ting (panel.js:818)
├── Bước nhận không phải "3. Lãnh đạo UBND xã"
│   └── 🔔 Dừng + ting (panel.js:818)
├── Tìm thấy đúng 1 dòng, bước đúng
│   ├── Chạy thử (thuThucThi) bật — 🔔 Dừng trước khi bấm Thực thi, bạn tự bấm (panel.js:4622)
│   ├── Bấm Thực thi → hộp đã biết → 🔧 Tự đồng ý
│   ├── Bấm Thực thi → hộp lạ → 🔔 Dừng + ting
│   └── Thành công → ✅ Ghi stage.ld
├── Đã bấm Thực thi, đang chờ xác nhận ("dấu đang chuyển")
│   └── ⚠ Hiện "đang chuyển, không có dấu lỗi" (panel.js:304)
├── optSangTB BẬT (mặc định): sau chuyển lãnh đạo xong
│   └── 🔧 Tự bấm "Về trang tiếp nhận hồ sơ", tiếp nhận luôn TB tiếp theo (panel.js:5534, 14633–14663)
└── optSangTB TẮT: sau chuyển lãnh đạo xong
    └── ↪ Dừng lại ở trang hiện tại, không tự sang TB tiếp
```

---

## Giai đoạn 9 — Hồ sơ quét (file scan)

```
Hồ sơ quét (Lưu kho hồ sơ quét)
├── Thư mục scan chưa gán
│   └── ⛔ Hiện nhắc gán đường dẫn thư mục
├── File quá lớn (> 80 MB)
│   └── ⛔ Từ chối đưa vào hàng chờ, hiện tên file và dung lượng (panel.js:9787)
├── Đường dẫn file quá dài (> 260 ký tự — giới hạn Windows)
│   └── ⛔ Từ chối, nhắc tên rút gọn 83 ký tự (SHORT83), không đoán DDK/TBXN (panel.js:9752, 9777–9779)
├── Tên file không có từ khóa "DDK" hoặc "TBXN"
│   └── ⛔ Từ chối, không đưa vào hàng chờ (panel.js:9782–9784)
├── File nằm trong thư mục TB X, nhưng TB X không có trong dữ liệu
│   └── ⛔ Từ chối, không đưa vào hàng chờ (panel.js:9791–9793)
├── File nằm trong thư mục TB X, số BN trong tên file KHÔNG khớp số BN của TB X
│   └── ⛔ Từ chối, hiện tên file và số BN mâu thuẫn (panel.js:9803–9805)
├── File trùng với file đã có trong hàng chờ (cùng tên + cùng bộ BN + cùng dung lượng)
│   └── 🔧 Bỏ qua, không thêm lại vào hàng chờ; đếm vào same
├── Trình duyệt không mở được file (đường dẫn dài, file trong ZIP, hoặc đã bị xóa)
│   └── ⛔ Ghi lỗi vào bad, file không vào hàng chờ (panel.js:9840–9842)
├── Không tìm thấy file DDK (Đơn đăng ký) cho TB này
│   └── 🔔 Dừng + ting chờ bạn gán file thủ công
├── Không tìm thấy file TBXN (Thông báo xác nhận)
│   └── 🔔 Dừng + ting chờ bạn gán file thủ công
├── Tên file không khớp soBienNhan
│   └── 🔔 Dừng + ting, hiện danh sách file gợi ý
├── Nhiều file cùng khớp
│   └── ❓ Hỏi chọn file nào
├── File đúng, cửa sổ "Lưu kho hồ sơ quét" mở
│   ├── CAPTCHA xuất hiện (ô "Tôi không phải là người máy" chưa tích)
│   │   └── 🔔 Dừng + ting chờ bạn tích (tối đa 10 phút; quá 10 phút → ⛔ dừng); sau khi xác nhận → 🔁 tự bấm Cập nhật lại (panel.js:10469–10506)
│   ├── Điền đủ → 🔧 Tự bấm Lưu
│   ├── Hộp xác nhận đã biết → 🔧 Tự đồng ý
│   └── Hộp lạ → 🔔 Dừng + ting
├── Lưu thành công
│   └── ✅ Ghi stage.quet
└── Đã lưu kho (stage.quet có giá trị)
    └── ↪ Bỏ qua bước này ở lần chạy tiếp
```

---

## Giai đoạn 10 — Quy trình 5 tác vụ & Kết ISO & Trả hồ sơ

```
Quy trình 5 tác vụ
├── Chưa thấy cửa sổ "Quy trình xử lý"
│   └── ⚠ Hiện "chưa thấy cửa sổ Quy trình — mở Xử lý hồ sơ" (panel.js:3398)
├── Tác vụ 1: Nhập đăng ký
│   ├── Chưa tick "Tiếp nhận hồ sơ"
│   │   └── 🔔 Dừng + ting chờ bạn tick
│   └── Tick xong → ✅ Sang tác vụ 2
├── Tác vụ 2–3: Cập nhật dữ liệu pháp lý
│   ├── 🤖 Tự bấm Xử lý tác vụ → Thực hiện → Đồng ý
│   ├── Hộp xác nhận đã biết → 🔧 Tự đồng ý
│   └── Hộp lạ → 🔔 Dừng + ting chờ bạn (panel.js:2719)
├── Kết ISO (tắt mặc định, bật theo cài đặt)
│   ├── "Tự Kết ISO" TẮT
│   │   └── ⚠ Dừng chờ bạn tự Kết ISO (panel.js:828)
│   ├── "Tự Kết ISO" BẬT và Quy trình chỉ thiếu Kết ISO
│   │   ├── 🔧 Tự bấm Xử lý tác vụ → Thực hiện → Đồng ý
│   │   ├── Tick "Đã xử lý"
│   │   └── Chuyển bước Trả kết quả → Trả hồ sơ
│   └── Quy trình còn thiếu tác vụ khác (không phải chỉ Kết ISO)
│       └── 🔔 Dừng + ting chờ bạn (panel.js:828)
├── Chạy thử (thuThucThi) bật ở bước Kết ISO
│   └── ⚠ Dừng trước Thực thi, bạn tự bấm Thực thi — 🤖 theo dõi kết quả rồi tiếp tục (panel.js:4267–4269)
├── Chuyển bước Trả kết quả (stage.trk) — bước trung gian trước Trả hồ sơ
│   ├── Chưa có stage.trk → 🤖 thực hiện Chuyển bước Trả KQ (panel.js:319)
│   └── Đã có stage.trk → ↪ Bỏ qua bước này, tiến sang Trả hồ sơ
├── Trả hồ sơ (Trả kết quả)
│   ├── Hộp hỏi xác nhận trả hồ sơ đã biết
│   │   └── 🔧 Tự đồng ý 1 lần (panel.js:2703)
│   ├── Hộp lạ / hộp báo lỗi
│   │   └── 🔔 Dừng + ting (panel.js:2719)
│   └── Trả thành công → ✅ Ghi stage.tra → stage.xong
└── Sau khi Trả hồ sơ
    └── ✅ TB Xong, sang TB tiếp theo
```

```mermaid
flowchart TD
    QT["Quy trình xử lý mở"] --> TV1["Tác vụ 1: Tiếp nhận hồ sơ"]
    TV1 -->|"chưa tick"| H1["🔔 Dừng + ting"]
    TV1 -->|"đã tick"| TV23["Tác vụ 2–3: Pháp lý"]
    TV23 -->|"hộp lạ"| H2["🔔 Dừng + ting"]
    TV23 -->|"OK"| ISO["Kết ISO"]
    ISO -->|"Tự Kết ISO TẮT"| H3["⚠ Dừng chờ bạn"]
    ISO -->|"Tự Kết ISO BẬT"| AutoISO["🔧 Tự Kết ISO"]
    AutoISO --> TRA["Trả hồ sơ"]
    H3 -->|"bạn Kết ISO xong"| TRA
    TRA -->|"hộp xác nhận đã biết"| AutoTra["🔧 Tự đồng ý"]
    TRA -->|"hộp lạ / lỗi"| H4["🔔 Dừng + ting"]
    AutoTra --> XONG["✅ TB Xong"]
```

---

## Giai đoạn 11 — Tìm hồ sơ (Xử lý công việc)

```
Tìm hồ sơ trong Danh sách thụ lý
├── Danh sách đang tải (spinner)
│   └── 🔁 Chờ tải xong, thử lại
├── Không thấy hồ sơ trong danh sách
│   ├── Trang có thêm trang (phân trang)
│   │   └── 🔧 Tự sang trang tiếp để tìm
│   └── Đã tìm hết các trang, không thấy
│       ├── Đã có mốc kq rõ ràng → ↪ Suy ra "Xong" (panel.js:313)
│       └── ldUnk — chưa có mốc lãnh đạo đã trả rõ ràng
│           └── ↪ Giữ ✓, đánh dấu ldUnk, kiểm lại mỗi 30 phút trong tối đa 10 ngày;
│               nếu hồ sơ xuất hiện lại (LD trả về muộn) → đổi TB về ◐, 🤖 làm tiếp Trả hồ sơ (panel.js:12437–12438)
├── Thấy hồ sơ ở đúng bước (Bước chờ xử lý)
│   └── ✅ Vào Xử lý hồ sơ → Quy trình
├── TB đang ✓ Xong nhưng hồ sơ VẪN CÒN trong DS thụ lý (sot flag)
│   ├── Lần đầu phát hiện → ↪ Đổi TB về ◐, 🤖 mở hồ sơ làm tiếp (panel.js:5003–5036)
│   └── Đã đổi về ◐ một lần rồi mà vẫn còn → ⚠ cảnh báo, giữ ◐; bạn tích ✓ lại bằng tay để thôi kiểm
├── Hồ sơ ở bước sai (đang chờ lãnh đạo)
│   └── ⚠ Hiện nhắc, bỏ qua lần này
├── Hồ sơ bị khoá (đang có người khác xử lý)
│   └── 🔔 Dừng + ting chờ bạn
└── Nhiều hồ sơ cùng số biên nhận
    └── ❓ Hỏi chọn hồ sơ đúng
```

---

## Giai đoạn 12 — Tiến độ & Trạng thái TB

```
Trạng thái TB (stage)
├── chua — Chưa xong (mặc định)
│   └── ✅ Tiện ích làm hết từ bước phù hợp
├── tn — Đã tiếp nhận (có stage.tn)
│   └── ↪ Bỏ qua Tiếp nhận, bắt đầu từ Chuyển tiếp
├── cv — Đã chuyển tiếp Chuyên viên
│   └── ↪ Bỏ qua Chuyển tiếp, nhảy sang Nhập đơn
├── don — Đã Hoàn tất đơn (có stage.don)
│   └── ↪ Bỏ qua Nhập đơn, nhảy sang Lãnh đạo
├── ld — Đã chuyển lãnh đạo
│   └── ↪ Nhảy sang Quy trình 5 tác vụ / Tìm hồ sơ
├── quet — Đã lưu kho hồ sơ quét
│   └── ↪ Bỏ qua bước Lưu kho ở lần chạy tiếp
├── trk — Đã chuyển bước Trả kết quả (bước trung gian trước Trả hồ sơ)
│   └── ↪ Bỏ qua bước Chuyển bước Trả KQ, nhảy sang Thực hiện Trả hồ sơ (panel.js:319, 396–418)
├── tra — Đã Trả hồ sơ (đang ở bước Trả kết quả)
│   └── ↪ Bỏ qua, suy ra Xong
├── xong — Xong hoàn toàn
│   └── ⏭ Bỏ qua TB này
├── hoan — Tạm hoãn (bạn đặt tay)
│   └── 🔔 Dừng + ting, hiện nút "Bỏ tạm hoãn"
├── Bạn chọn "↺ Làm lại từ Tiếp nhận hồ sơ" (redo)
│   └── 🔧 Xóa HẾT lịch sử TB (mốc, thửa đã nhập, skipMap, dấu ✓, dấu tạm hoãn, bộ đếm thử lại — chỉ giữ dấu ack);
│       ghi dấu rd; 🤖 tiếp nhận lại TB từ đầu (panel.js:462–480)
└── Bạn tự sửa trạng thái (kéo xuống chọn)
    └── ✅ Tiện ích theo trạng thái mới
```

---

## Vai trò Lãnh đạo — Luồng ký duyệt & chuyển bước 4

> Luồng riêng biệt, song song với luồng Chuyên viên. Kích hoạt khi optVaiTro = "ld" (panel.js:744).

```
Vai trò Lãnh đạo (runLeader — panel.js:5751–6220)
├── Tiền kiểm (ldPre) trước khi làm bất kỳ hồ sơ nào
│   ├── Tài khoản đang đăng nhập ≠ tài khoản lãnh đạo cài đặt
│   │   └── ⛔ ldBlockErr — dừng hẳn, bảng hiện lỗi cài đặt, không tự làm lại (panel.js:5768–5773)
│   ├── Chưa đặt tài khoản nhận bước 4 (Chuyên viên hoàn tất hồ sơ)
│   │   └── ⛔ ldBlockErr — nhắc điền ô Chuyên viên hoặc "Người nhận bước 4" (panel.js:5774–5775)
│   └── Tài khoản nhận bước 4 trùng với tài khoản lãnh đạo
│       └── ⛔ ldBlockErr — nhắc điền tài khoản chuyên viên vào ô "Người nhận bước 4" (panel.js:5776–5777)
├── Quy trình hồ sơ không phải "Ký duyệt hồ sơ"
│   └── ⛔ Dừng hồ sơ đó (không tính lỗi chung) (panel.js:5942)
├── Hồ sơ lỗi tối đa LD_MAX = 3 lần
│   └── ⊘ Bỏ qua hồ sơ sau 3 lần lỗi, làm hồ sơ khác (panel.js:12584)
├── Chạy thử (thuThucThi) bật
│   └── 🔔 Dừng trước Thực thi, bạn tự bấm Thực thi — 🤖 theo dõi kết quả rồi tiếp tục (panel.js:5878)
├── Cửa sổ chọn người bước 4 mở — đang chọn người khác tài khoản nhận bước 4
│   └── ⛔ Dừng, không đổi người, không bấm Thực thi (panel.js:5843–5847)
├── Ký duyệt và chuyển bước 4 thành công
│   └── ✅ Ghi mốc lãnh đạo; sang hồ sơ tiếp theo
└── ldUnk — sau khi ký, hồ sơ biến mất khỏi DS nhưng chưa có mốc rõ ràng
    └── ↪ Xem Giai đoạn 11 (ldUnk flag)
```

---

## Giai đoạn 13 — Phiên / Trang / Hộp hỏi

```
Phiên & Trang
├── Trang không trả lời lệnh (timeout)
│   └── ⛔ Dừng, kêu ting (panel.js:2626)
├── VBDLIS đổi giao diện (không tìm thấy ô/nút)
│   ├── Phát hiện khi bật "Kiểm tra trang"
│   │   └── ⚠ Hiện danh sách nhãn → ô để gửi hỗ trợ (panel.js:2470)
│   └── Phát hiện khi điền (ô lệch)
│       └── 🔔 Dừng + ting
├── Có CAPTCHA / reCAPTCHA / hCaptcha (NS_CAPTCHA, cap=1)
│   ├── Chưa giải → 🔔 Dừng + ting chờ bạn giải (panel.js:2629)
│   └── Bạn đã giải xong → 🔁 Tự chạy lại TB mà KHÔNG tính là lần lỗi TB (panel.js:7311, 15117–15157)
├── Bảng tiện ích mất kết nối (DEAD_MSG — extension reload khi bảng đang mở)
│   └── ⛔ Bảng hiện "Bảng này đã mất kết nối — bấm biểu tượng tiện ích (Alt+Q) để mở bảng mới" (panel.js:22, 1337)
├── Bảng tiện ích bị ẩn / đóng
│   └── ⛔ Tự dừng 🤖 Tự động (panel.js:3132)
├── Tiện ích vừa tải lại (extension reload — NS_HARD)
│   └── ⛔ Dừng 🤖 Tự động, bạn bật lại

Hộp hỏi (dialog)
├── Hộp đã biết / đã dạy (AUTO_DIALOGS)
│   └── 🔧 Tự trả lời đúng hộp (panel.js:1398)
├── Hộp chưa biết (lạ)
│   └── 🔔 Dừng + ting chờ bạn trả lời (panel.js:1442)
├── Chờ hộp hỏi quá 20 phút
│   └── ⛔ Dừng (panel.js:3167)
├── Bạn tự trả lời hộp → tiện ích học (tab Trường)
│   └── ✅ Lần sau tự trả lời
└── Hộp xác nhận trả hồ sơ
    └── 🔧 Tự đồng ý 1 lần duy nhất (panel.js:2703)
```

---

## Giai đoạn 14 — Mẫu (tab Trường)

```
Mẫu tab Trường (template cho ô và nút)
├── Chưa có mẫu
│   └── ✅ Tiện ích điền tất cả ô có dữ liệu TB (không lọc)
├── Có mẫu — chỉ điền ô đã tích
│   ├── Ô bỏ tích / không có trong mẫu
│   │   └── ⏭ Không điền
│   ├── Ô bắt buộc bỏ tích, trang đang trống/lệch
│   │   └── ⚠ Hiện "⚠ ô bắt buộc bỏ tích" (panel.js:1781)
│   └── Ô tích và dữ liệu khớp
│       └── ✅ Điền
├── Mẫu có nút được tích
│   ├── Nút không còn trên trang lúc này
│   │   └── ⏭ Bỏ qua nút đó (panel.js:1476)
│   ├── Nút có trên trang, điền ô xong
│   │   └── ✅ Bấm nút
│   └── Còn ô chưa điền được
│       └── ⛔ Không bấm bất kỳ nút nào (panel.js:1371)
├── Mẫu hộp hỏi (tích hộp + câu trả lời)
│   └── 🔧 Tự trả lời đúng hộp đó (panel.js:1052)
└── Chưa có ô / nút nào tích trong mẫu
    └── ⛔ Báo "mẫu chưa có ô/nút nào được tích" (panel.js:1376)
```

---

## Giai đoạn 15 — Bảng kiểm tra & Tự động liên tục

```
🤖 Tự động liên tục
├── Bạn bấm Dừng / tắt 🤖
│   └── ⛔ Dừng ngay, không tự chạy lại (panel.js:2642)
├── Lỗi chung (mọi TB đều vướng): không có dữ liệu, sai tài khoản, timeout
│   └── ⛔ Dừng (panel.js:2626)
├── Lỗi chung NS_GLOBAL — không phải lỗi của riêng TB (không tìm thấy ô tìm kiếm, mất kết nối, trang không chuyển)
│   ├── Thử lại tối đa 4 lần (đếm riêng bằng key glob:id, tách biệt với RESUME_MAX)
│   └── Vẫn vậy → ⚠ Báo bạn 1 lần (needYou), ghi noted=1; không tạm hoãn hàng loạt TB (panel.js:2641, 7316, 15128–15140)
├── Lỗi riêng TB (chỉ TB này vướng)
│   ├── Tự động bật → 🔁 Tạm hoãn TB, thử TB tiếp
│   └── 5 TB liên tiếp đều vướng → ⛔ Tắt 🤖 (NS_MAX) (panel.js:7263, 15163)
├── Bạn gõ / bấm trên trang VBDLIS
│   └── ↪ Dừng tạm 2 giây rồi chạy lại (panel.js:2679)
├── Bạn chọn người khác ở cửa sổ chọn người
│   └── ⛔ Dừng, không tự chạy lại TB đó (panel.js:2646)
├── 🤖 đang bật ở tab khác (nhiều tab)
│   └── ⚠ Chú ý: nhiều tab chung 1 hồ sơ Chrome → có thể văng phiên
└── Tiện ích điền xong 1 TB → tự chuyển TB tiếp
    └── ✅ Lặp lại vòng lặp
```

---

## Bảng tổng hợp trường dữ liệu đầu vào

| Trường | Bắt buộc? | Định dạng đúng | Thiếu thì | Sai/không khớp thì |
|--------|-----------|----------------|-----------|---------------------|
| soBienNhan | **Có** | Chuỗi không rỗng | ⛔ Chặn trước Lưu hồ sơ | ❓ Hỏi xác nhận (nếu mã đơn khác) |
| nguoiNop.hoTen | **Có** | Chuỗi không rỗng | ⛔ Chặn | ⚠ Điền nguyên bản |
| nguoiNop.diaChi | **Có** | Chuỗi không rỗng | ⛔ Chặn | ⚠ Điền nguyên bản |
| nguoiSuDung[].hoTen | **Có** | Chuỗi không rỗng | ⛔ Chặn trước nhập đơn | ⚠ Điền nguyên bản |
| nguoiSuDung[].soGiayTo | Không | 9 hoặc 12 chữ số | ⚠ Dùng hoTen làm khóa | ⚠ Điền, hiện nhắc kiểm tra |
| nguoiSuDung[].gioiTinh | Không | Nam/Nữ | ⚠ Chọn tay | 🔧 Tự map nếu nhận ra |
| thua[].soThua | **Có** | Số | ⏭ Bỏ qua thửa đó | — |
| thua[].soTo | **Có** | Số | ⏭ Bỏ qua thửa đó | — |
| thua[].dienTich | Không | Số thực ≥ 0 | ⚠ Nhắc điền tay | 🔧 normArea tự sửa phẩy/chấm |
| thua[].dienTichPL | Không | Số thực ≥ 0 | 🔧 Dùng dienTich thay thế | ⚠ Hiện nhắc kiểm tra |
| thua[].mucDich | Không | Mã mục đích hợp lệ | ⚠ Chọn tay | ⚠ Hiện nhắc kiểm tra |
| thua[].diaChi | Không | Chuỗi | 🔧 Tự điền diaChiTaiSan (autoFill) | — |
| thua[].thoiHan | Không | Chuỗi | Đất ở: 🔧 Dùng "Lâu dài" (DAT_O_THOI_HAN); đất khác: 🔧 Dùng DEFAULT_THOI_HAN | Đất ở ≠ "Lâu dài": 🔧 Ghi đè + ⚠ nhắc |
| thua[].nguonGoc | Không | Chuỗi | Đất ở: 🔧 Dùng DAT_O_NGUON_GOC "có thu tiền"; đất khác: 🔧 Dùng DEFAULT_NGUON_GOC | Đất ở ≠ "có thu tiền": 🔧 Ghi đè + ⚠ nhắc |
| ghiChu | Không | Chuỗi | — | ⚠ Hiện dòng cảnh báo |

### Quy tắc của app VbdlisAuto (khác tiện ích panel.js)

Các nhánh ⛔ / ⚠ / ❓ ở trên mô tả **tiện ích gốc** (panel.js). App VbdlisAuto kiểm **mọi cột Excel ngay khi nạp file** và **bỏ luôn TB có dữ liệu sai/thiếu** (không hỏi, không nhập dở); chỉ TB đủ dữ liệu mới được đưa lên VBDLIS (người dùng chốt 27/11/2026). Ngoài các mã T01–T09, C01–C10, D01–D07 đã có, app thêm:

- **T10** số TB không phải số · **T11** địa chỉ tài sản quá ngắn / không có chữ · **T12** dòng nối tiếp ghi Số biên nhận / Địa chỉ / Người nộp / MĐSD / Thời hạn / Nguồn gốc khác dòng đầu
- **C11** còn phần không đọc được · **C12** họ tên có số hoặc 1 chữ · **C13** CCCD chỉ 9 số · **C14** CCCD cho năm sinh vô lý; người nộp ghi riêng được kiểm như chủ sử dụng
- **D01** (bổ sung) tờ/thửa = 0 · **D08** ô thửa còn phần không đọc được · **D09** diện tích ≤ 0 · **D10** MĐSD sai dạng · **D11** MĐSD lạ (⚠, vẫn chạy) · **D12** thời hạn sai dạng · **D13** nguồn gốc không rõ

Nút Chạy chỉ bị khóa khi lỗi ở cấp file hoặc mọi TB đều lỗi. Chi tiết mã: [README.md §5](README.md).

---

## Tóm tắt cho thiết kế app 1 nút

### Những gì PHẢI dừng và hỏi người dùng (không thể tự xử lý)

1. **Số biên nhận trống** → không thể tiếp nhận, cần sửa Excel trước (app: TB này bị bỏ qua, các TB khác vẫn chạy)
2. **Mã đơn VBDLIS khác số biên nhận** → khả năng nhầm hồ sơ, cần xác nhận
3. **Hộp hỏi lạ trên VBDLIS** (chưa dạy) → không dám tự trả lời
4. **CAPTCHA xuất hiện** → chỉ người thật giải được
5. **Thửa đất đã tồn tại** → cần quyết định: bỏ qua hay ghi đè
6. **Giấy tờ tùy thân đã tồn tại** → cần quyết định: dùng lại hay tạo mới
7. **Không tìm thấy dòng tài khoản đúng** khi chuyển tiếp/chuyển lãnh đạo
8. **File scan không tìm thấy** → cần gán thủ công
9. **TB tạm hoãn** → cần bạn quyết định tiếp tục hay không
10. **5 TB liên tiếp đều vướng (NS_MAX)** → tắt 🤖, chờ bạn kiểm tra trang

### Những gì CÓ THỂ tự sửa (không cần dừng)

1. Dấu phẩy/chấm trong diện tích → `normArea` tự chuẩn hóa
2. Khoảng trắng thừa trong số biên nhận → `trim` tự động
3. Địa chỉ thửa trống → dùng địa chỉ tài sản (diaChiTaiSan); nếu cũng trống thì dùng địa chỉ người nộp thay
4. Diện tích pháp lý trống → dùng diện tích gốc thay
5. Nguồn gốc trống → dùng giá trị mặc định `DEFAULT_NGUON_GOC`
6. Hộp hỏi đã biết/đã dạy → tự trả lời đúng
7. TB đã tiếp nhận → không tiếp nhận lại: sang «Xử lý công việc», tìm hồ sơ theo số biên nhận rồi làm tiếp bước sau (panel.js:6524–6536); chỉ khi vẫn đứng ở bước Lưu tiếp nhận mới ❓ hỏi «Vẫn tiếp nhận TB …» để tránh tạo hồ sơ trùng (panel.js:6668)
8. TB đã Hoàn tất đơn → bỏ qua nhập đơn

### Những gì CHỈ GHI LOG (không dừng, không sửa)

1. Trùng thửa với TB khác → hiện cảnh báo, bạn tự kiểm tra
2. Ghi chú TB không rỗng → hiện nội dung ghi chú
3. Số ô lệch (bad > 0) → hiện số lệch
4. Ô bắt buộc bỏ tích ở mẫu → hiện nhắc điền tay
5. Thửa thiếu diện tích/mục đích → hiện nhắc điền tay
6. Chưa chắc chắn hồ sơ (khi 🤖 bật) → hiện cảnh báo, vẫn Lưu

---

## Thống kê tổng hợp

| Giai đoạn | Số trường hợp duy nhất |
|-----------|------------------------|
| 1. Đầu vào CSV/Excel | 50 |
| 2. Dữ liệu chung & Trạng thái TB | 13 |
| 3. Tiếp nhận hồ sơ (Bước 1) | 13 |
| 4. Chuyển tiếp Chuyên viên (Bước 2) | 10 |
| 5. Nhập Chủ sử dụng (Bước 3a) | 15 |
| 6. Nhập Thửa đất (Bước 3b) | 13 |
| 7. Lưu / Hoàn tất đơn (Bước 3c) | 11 |
| 8. Chuyển lãnh đạo (Bước 4) | 9 |
| 9. Hồ sơ quét | 19 |
| 10. Quy trình 5 tác vụ & Kết ISO & Trả hồ sơ | 16 |
| 11. Tìm hồ sơ | 10 |
| 12. Tiến độ & Trạng thái TB | 12 |
| Vai trò Lãnh đạo | 8 |
| 13. Phiên / Trang / Hộp hỏi | 13 |
| 14. Mẫu (tab Trường) | 9 |
| 15. 🤖 Tự động liên tục | 10 |
| **Tổng** | **231** |

> Cập nhật sau khi bổ sung các trường hợp từ panel.js còn thiếu và sửa các mô tả sai.
