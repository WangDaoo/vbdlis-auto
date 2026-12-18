"""Danh mục lỗi lúc chạy (sinh từ bảng lỗi của tiện ích — README §8.2).

action: warn = ghi cảnh báo rồi đi tiếp; skip_thua = bỏ thửa; skip_tb = tạm hoãn TB;
retry = thử lại tối đa 2 lần; stop_worker = dừng luồng; lock_M = khóa TB (cần kiểm tra tay, không tự chạy lại).
"""

RUNTIME = {
    'K-CHUAPORT': ('any', 'stop_worker', 'Bước này chưa được viết cho bản Python – tạm dùng tiện ích Chrome'),
    'W-SBN-DUNG': ('A', 'warn', 'Số biên nhận … đã được sử dụng cho hồ sơ khác'),
    'W-THUA-TONTAI': ('A', 'warn', 'THÔNG BÁO – Thửa đất đã tồn tại (Tiếp nhận) – bỏ qua thêm thửa, Nhập đơn thêm sau, làm tiếp'),
    'W-TONTAI-MOITHUA': ('B', 'skip_tb', 'Thửa đã tồn tại (trong cửa sổ Nhập đơn đăng ký) – tạm hoãn cả TB, không lưu đơn thiếu thửa (tiện ích 1.22.3)'),
    'W-GTTT-TONTAI': ('B', 'warn', 'Giấy tờ tùy thân đã tồn tại'),
    'W-CAPNHAT-DIACHI': ('A', 'warn', 'Cập nhật địa chỉ tài sản – Đồng ý / Không'),
    'W-MADON': ('B', 'skip_tb', 'Mã đơn trên trang khác Số biên nhận của TB – không nhập để tránh nhập nhầm hồ sơ'),
    'W-DOICHIEU': ('B', 'skip_tb', 'Phiếu đối chiếu: <n> ô lệch so với dữ liệu (ví dụ: Thửa 12.346: diện tích trang 802 ≠ dữ liệu 820)'),
    'W-PHAPLY': ('C', 'skip_tb', 'Không thể cập nhật dữ liệu pháp lý'),
    'W-KYSO': ('C', 'skip_tb', 'Tập tin … chưa được ký số'),
    'W-KETISO-LK3': ('C', 'warn', 'HỒ SƠ CHƯA ĐÁP ỨNG LIÊN KẾT 3 KHỐI LIÊN KẾT KHÔNG GIAN – Thửa đất … không tồn tại dữ liệu không gian. Bạn có thật sự muốn tiếp tục thực hiện kết ISO hay không?'),
    'W-TRAHOSO-LK3': ('C', 'warn', 'Hồ sơ chưa đáp ứng liên kết 3 khối … Bạn có muốn tiếp tục trả hồ sơ?'),
    'W-CHONNGUOI': ('any', 'skip_tb', 'Không tìm thấy đúng 1 dòng tài khoản trong cửa sổ Chọn người xử lý tác vụ tiếp theo'),
    'W-HOPLA': ('any', 'skip_tb', 'Hộp thoại lạ – tiện ích không nhận ra và dừng lại'),
    'W-MANHINH': ('any', 'skip_tb', 'Màn hình trên Chrome không đúng / đã đổi so với lúc bấm – mở lại đúng hồ sơ rồi bấm lại'),
    'W-DUP-HOSOSO': ('C', 'skip_tb', 'Có <n> hồ sơ cùng số biên nhận <KH…> (ngày tiếp nhận khác nhau – trùng?)'),
    'W-TRAHOSO-Q': ('C', 'warn', 'Bạn có thật sự muốn trả hồ sơ hay không? – Đồng ý / Không'),
    'W-LUUHOSO-Q': ('A', 'warn', 'XÁC NHẬN THÊM MỚI HỒ SƠ – Bạn có thật sự muốn thêm mới hồ sơ hay không?'),
    'W-CHUYEN-Q': ('any', 'warn', 'Hộp xác nhận chuyển tiếp – Bạn có muốn chuyển tiếp hồ sơ?'),
    'W-TOAST-LOI': ('any', 'skip_tb', 'Trang báo lỗi: "<nội dung toast>"'),
    'K-TIMEOUT': ('any', 'retry', 'Hết thời gian chờ phần tử / trang phản hồi'),
    'K-KHONGTHAY': ('any', 'retry', 'Không tìm thấy nút / ô cần điền trên trang'),
    'K-CRASH': ('any', 'stop_worker', 'Chrome / ChromeDriver bị tắt đột ngột hoặc không phản hồi'),
    'K-NGOAILE': ('any', 'stop_worker', 'Lỗi chương trình ngoài dự kiến, đã dừng luồng'),
    'M-CHUARO': ('any', 'lock_M', 'Lỗi chương trình khi còn mốc chưa xác nhận, kiểm tra tay trên VBDLIS'),
    'K-TRANG-LAI': ('any', 'retry', 'Trang VBDLIS tải lại bất ngờ giữa chừng'),
    'K-CUASO-SAI': ('B', 'retry', 'Cửa sổ hiện không phải cửa sổ cần điền (đang mở cửa sổ khác)'),
    'S-DANGXUAT': ('login', 'stop_worker', 'Phiên đăng nhập hết hạn – bị đưa về trang đăng nhập'),
    'S-CAPTCHA': ('C', 'wait_captcha', 'Vui lòng giải CAPTCHA trên cửa sổ Chrome rồi bấm Tiếp tục'),
    'M-LUUHOSO': ('A', 'lock_M', 'Đã bấm Lưu hồ sơ nhưng chưa xác nhận – cần kiểm tra tay trên VBDLIS'),
    'M-THUCTHI': ('any', 'lock_M', 'Đã bấm Thực thi chuyển bước nhưng chưa xác nhận – cần kiểm tra tay'),
    'M-KETISO': ('C', 'lock_M', 'Kết ISO chưa xác nhận xong (đã bấm Thực hiện mà chưa thấy thành công, hoặc trang chưa tự tích «Đã xử lý») – kiểm tra tay; đã Kết ISO thật thì tích tay «Đã xử lý» rồi chọn «Đã kiểm» / chạy lại'),
    'M-TRAHOSO': ('C', 'lock_M', 'Đã bấm Thực hiện Trả hồ sơ nhưng chưa xác nhận xong – kiểm trên VBDLIS: hồ sơ đã rời danh sách «Xử lý công việc» là đã trả, chọn «Đã kiểm»'),
    'W-CHOHOSO-LD': ('C', 'warn', 'Không tìm thấy hồ sơ trong Danh sách hồ sơ thụ lý – TB vẫn đang chờ Lãnh đạo ký'),
    'W-SBN-THIEU': ('B', 'skip_tb', 'TB chưa có Số biên nhận – chạy Tiếp nhận trước hoặc ghi Số biên nhận (15 số) vào Excel'),
    'W-THIEUFILE': ('any', 'skip_tb', 'Thiếu file PDF cần tải lên Lưu kho hồ sơ quét (Đơn đăng ký / Thông báo thửa)'),
    'W-KHONGTHAYHS': ('any', 'skip_tb', 'Không tìm thấy hồ sơ theo Số biên nhận trong Danh sách hồ sơ thụ lý (chưa tới lượt / đã chuyển đi)'),
    'M-PHAPLY': ('C', 'lock_M', 'Đã bấm Thực hiện Cập nhật dữ liệu pháp lý nhưng chưa xác nhận xong – cần kiểm tra tay trên VBDLIS (xong thật thì tích «Đã xử lý» rồi chọn «Đã kiểm»)'),
    'M-GIAYTO': ('C', 'lock_M', 'Đã tải / Cập nhật Giấy tờ đính kèm nhưng chưa xác nhận xong – cần kiểm tra tay (lượt chạy lại app mở tác vụ xem: đủ dòng + tập tin + «gửi về một cửa» thì chỉ Đóng, thiếu thì làm tiếp)'),
    'M-LUUKHO': ('C', 'lock_M', 'Đã bấm Cập nhật Lưu kho hồ sơ quét nhưng chưa xác nhận xong – kiểm tra tay trên VBDLIS: đủ hồ sơ quét (Đơn + Thông báo) thì tích «Đã xử lý» rồi chọn «Đã kiểm»'),
    'W-KETISO-TAY': ('C', 'skip_tb', 'Đang để Kết ISO làm tay – Kết ISO trên VBDLIS rồi chạy lại, app tự bỏ qua bước đã tích'),
    'M-SOTHUTU': ('B', 'lock_M', 'Đã bấm «…» lấy Số thứ tự hồ sơ nhưng chưa thấy số – kiểm tra tay (mỗi lần bấm VBDLIS cấp một số mới, app không bấm lại)'),
    'W-KETISO-TICK': ('C', 'warn', 'Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS'),
    'W-GHICHU': ('any', 'warn', 'Ghi chú khi chạy (trang báo, tool đã xử lý theo tiện ích rồi làm tiếp)'),
    'W-5TB-LIEN': ('any', 'stop_worker', '5 TB liên tiếp tạm hoãn không làm được bước nào – có thể trang đổi giao diện hoặc mạng lỗi'),
    'W-TRUNG-THUA-ALL': ('A', 'skip_tb', 'Mọi thửa của TB <x> đều bị bỏ qua – không còn thửa nào để tiếp nhận'),
    'W-NHIEU-TB-MADON': ('B', 'skip_tb', 'Mã đơn <x> khớp cả TB <a>, <b>, … (dữ liệu trùng số biên nhận) – chọn đúng TB rồi bấm Chạy cả TB'),
    'W-TAIKHOAN': ('B', 'skip_tb', 'Tài khoản đang đăng nhập là "<me>", khác ô «Tài khoản đang dùng» trong cài đặt ("<acc>") – sửa ở tab Cài đặt, mục «Tài khoản chuyển tiếp»'),
}

ACTION_VI = {
    "warn": "Cảnh báo, chạy tiếp",
    "skip_thua": "Bỏ thửa, chạy tiếp",
    "skip_tb": "Tạm hoãn TB",
    "retry": "Thử lại",
    "stop_worker": "Dừng luồng",
    "lock_M": "Khóa TB – kiểm tra tay",
    "wait_captcha": "Chờ người dùng giải CAPTCHA",
}

CIRCUIT_BREAKER = 5   # 5 TB liên tiếp thất bại → dừng luồng (W-5TB-LIEN)
MAX_RETRY = 2

def describe(code: str) -> str:
    st, act, msg = RUNTIME.get(code, ("", "", code))
    return f"{code} – {msg}"

def action_of(code: str) -> str:
    return RUNTIME.get(code, ("", "skip_tb", ""))[1]
