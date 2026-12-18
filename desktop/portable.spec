# -*- mode: python ; coding: utf-8 -*-
"""Đóng một EXE Windows cho cả ba địa bàn, không quét thư mục dữ liệu."""
from pathlib import Path
import sys

desktop = Path(SPECPATH)
root = desktop.parent
sys.path.insert(0, str(root))
from desktop.server import AREAS

# load_module() chọn địa bàn lúc chạy. Khai báo các gói gốc để PyInstaller
# phân tích import tương đối của từng gói, kể cả các mô-đun chỉ dùng khi chạy thật.
modules = ["desktop.backend", "selenium.webdriver.chrome.webdriver"]
packages = []
for key in AREAS:
    pkg = f"{key}.app_python.vbdlis_auto"
    packages.append(pkg)
    for name in ("catalog", "cdp", "chrome", "config", "engine", "excel_io", "models",
                 "parsing", "scan_dir", "state", "tao_file_mau", "validator"):
        modules.append(f"{pkg}.{name}")
    if key != "viet-yen":
        modules.extend([f"{pkg}.np_lib", f"{pkg}.sbn_match"])
    if key == "bac-lung":
        modules.append(f"{pkg}.journal")

web = [(str(file), "desktop/web") for file in (desktop / "web").iterdir()
       if file.suffix in (".html", ".js", ".css")]
a = Analysis([str(root / "VBDLIS.pyw")], pathex=[str(root)], datas=web,
             hiddenimports=modules, excludes=["numpy", "pandas", "lxml", "playwright", "pytest",
                                             "sider_captcha_solver", "onnxruntime", "torch"])
# backend.py dùng import tương đối. Mỗi địa bàn cần một bản trong namespace riêng.
for pkg in packages:
    a.pure.append((f"{pkg}.backend", str(desktop / "backend.py"), "PYMODULE"))
# Hook Selenium lấy tất cả hệ điều hành. Chỉ Windows cần giải nén khi chạy.
a.datas = [item for item in a.datas if Path(item[0]).name != "selenium-manager"]
required = set(modules + ["desktop.portable", "tkinter.filedialog", "openpyxl", "websocket"])
missing = required.difference(item[0] for item in a.pure)
if missing or not any(Path(item[0]).name == "selenium-manager.exe" for item in a.datas + a.binaries):
    raise SystemExit(f"Thiếu Selenium Manager hoặc mô-đun bắt buộc: {sorted(missing)}")

pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name="VBDLIS", console=False,
          upx=False, icon=str(desktop / "VBDLIS.ico"))
