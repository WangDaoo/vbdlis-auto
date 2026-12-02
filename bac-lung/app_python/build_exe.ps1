# Đóng gói VbdlisAuto-BacLung.exe (một file, không cửa sổ console). Chạy trong thư mục app_python.
# Cần: pip install pyinstaller openpyxl selenium
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
python -m PyInstaller --noconfirm --clean --onefile --windowed `
  --name VbdlisAuto-BacLung `
  --collect-data selenium `
  --hidden-import openpyxl `
  --exclude-module numpy --exclude-module PIL --exclude-module lxml `
  --exclude-module pandas --exclude-module matplotlib --exclude-module IPython `
  --distpath dist --workpath build --specpath build `
  run_vbdlis_auto.py
Write-Host "Xong: $PSScriptRoot\dist\VbdlisAuto-BacLung.exe"
