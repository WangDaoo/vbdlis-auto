"""Kiểu dữ liệu dùng chung."""
from __future__ import annotations

from dataclasses import dataclass, field

BLOCK = "⛔"   # lỗi cứng — khóa nút Chạy
FIX = "🔧"     # app tự chuẩn hóa
WARN = "⚠"     # cảnh báo

# Trạng thái TB (cột Trạng thái của lưới và file kết quả)
ST_CHUA = "Chưa chạy"
ST_CHO = "Chờ"
ST_DANG = "đang chạy"
ST_TIEPNHAN = "○ Đã tiếp nhận"
ST_CHUYENLD = "◐ Đã chuyển LĐ"
ST_XONG = "✓ Xong"
ST_DULIEU = "✗ Dữ liệu"
ST_LOI = "✗ Lỗi"
ST_KIEMTAY = "⚠ Cần kiểm tra tay"
ST_CHAYTHU = "◇ Chạy thử xong"


@dataclass
class Issue:
    code: str
    level: str          # BLOCK / FIX / WARN
    message: str
    tb: str = ""        # số TB, "" nếu cấp file
    row: int = 0        # hàng Excel (1-based), 0 nếu không rõ
    where: str = ""     # "Chủ 1", "Thửa 2", "File"…

    def line(self) -> str:
        return f"{self.code} – {self.message}"


@dataclass
class HoSo:
    tb: str
    row: int                                   # hàng Excel đầu tiên của TB
    rows: list[int] = field(default_factory=list)
    so_bien_nhan: str = ""
    so_bien_nhan_raw: str = ""
    dia_chi: str = ""
    nguoi_nop: dict = field(default_factory=dict)
    nguoi_nop_raw: str = ""
    chu: list[dict] = field(default_factory=list)
    thua: list[dict] = field(default_factory=list)
    files: list[dict] = field(default_factory=list)
    chung: dict = field(default_factory=dict)  # mdsd / thoi_han / nguon_goc chung
    ghi_chu: str = ""
    conflicts: list = field(default_factory=list)   # (mã, lời) – dòng nối tiếp ghi khác dòng đầu
    issues: list[Issue] = field(default_factory=list)
    # trạng thái chạy (chỉ trong bộ nhớ; bền vững nằm ở StateStore)
    status: str = ST_CHUA
    step: str = ""
    worker: str = ""
    errors: list[str] = field(default_factory=list)
    finished_at: str = ""
    screenshot: str = ""
    hoan: bool = False                         # ⏸ Tạm hoãn (người dùng đặt) – app không chạy TB này

    @property
    def blocked(self) -> bool:
        return any(i.level == BLOCK for i in self.issues)

    def warnings_text(self) -> str:
        return "\n".join(i.line() for i in self.issues if i.level in (FIX, WARN))

    def errors_text(self) -> str:
        data = [i.line() for i in self.issues if i.level == BLOCK]
        return "\n".join(data + self.errors)


@dataclass
class Dataset:
    path: str
    sheet: str = ""
    header_row: int = 0                      # 1-based
    columns: dict = field(default_factory=dict)   # key → chỉ số cột 1-based
    hoso: list[HoSo] = field(default_factory=list)
    file_issues: list[Issue] = field(default_factory=list)

    def all_issues(self) -> list[Issue]:
        out = list(self.file_issues)
        for h in self.hoso:
            out.extend(h.issues)
        return out

    def count(self, level: str) -> int:
        return sum(1 for i in self.all_issues() if i.level == level)
