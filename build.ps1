# Сборка ChzCsvConverter.exe (Windows)
# Использование: .\build.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

python -m PyInstaller --noconfirm --onefile --windowed `
    --name "ChzCsvConverter" `
    --icon "reprice_logo.ico" `
    --version-file "version_info.py" `
    chz_csv_converter.py

if ($LASTEXITCODE -ne 0) { throw "Сборка не удалась" }
Write-Host "Готово: dist\ChzCsvConverter.exe" -ForegroundColor Green
