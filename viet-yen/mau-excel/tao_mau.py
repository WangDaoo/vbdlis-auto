"""Tạo lại 2 file Excel MẪU (dữ liệu GIẢ) cho app VBDLIS Auto – Việt Yên.

    python viet-yen/mau-excel/tao_mau.py   → ghi vào thư mục viet-yen/mau-excel/

Ra (dạng 1 dòng / TB – chính là nút «Tạo file mẫu» của app):
  viet-yen_mau_dung.xlsx     không lỗi cứng
  viet-yen_mau_co_loi.xlsx   cố ý có lỗi (trùng TB, năm sinh lệch CCCD, thiếu thửa, sai độ dài số giấy tờ)
Mọi họ tên, số giấy tờ, số TB, tờ/thửa đều GIẢ.
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def main(out: str = HERE) -> list[str]:
    os.makedirs(out, exist_ok=True)
    sys.path.insert(0, os.path.join(os.path.dirname(HERE), "app_python"))
    from vbdlis_auto import tao_file_mau  # mẫu dạng 1 dòng / TB của chính app Việt Yên
    made = []
    for src in tao_file_mau.write_samples(out):
        dst = os.path.join(out, "viet-yen_" + os.path.basename(src))
        os.replace(src, dst)
        made.append(dst)
    return made


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    print("\n".join(main(sys.argv[1] if len(sys.argv) > 1 else HERE)))
