# Đóng gói VbdlisAuto-BacLung.exe (một file, không cửa sổ console). Chạy trong thư mục app_python.
# Cần: pip install pyinstaller openpyxl selenium
param([switch]$Fast)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$layout = if ($Fast) { "--onedir" } else { "--onefile" }
python -m PyInstaller --noconfirm --clean $layout --windowed `
  --name VbdlisAuto-BacLung `
  --collect-data selenium `
  --hidden-import openpyxl `
  --exclude-module numpy --exclude-module PIL --exclude-module lxml `
  --exclude-module pandas --exclude-module matplotlib --exclude-module IPython `
  --distpath dist --workpath build --specpath build `
  run_vbdlis_auto.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
$output = if ($Fast) { "dist\VbdlisAuto-BacLung\VbdlisAuto-BacLung.exe" } else { "dist\VbdlisAuto-BacLung.exe" }
Write-Host "Xong: $PSScriptRoot\$output"
