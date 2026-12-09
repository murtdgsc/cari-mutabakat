# Yeni sürüm dosyalarını kopyaladıktan sonra çalıştırın (veriler ve .env korunur)
$AppDir = Split-Path -Parent $PSScriptRoot
Set-Location $AppDir
Stop-ScheduledTask -TaskName "CariMutabakat" -ErrorAction SilentlyContinue
Get-CimInstance Win32_Process -Filter "Name='python.exe'" | Where-Object { $_.CommandLine -like "*app.py*" -and $_.ExecutablePath -like "$AppDir*" } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
& ".venv\Scripts\python.exe" -m pip install -r requirements.txt -q
Start-ScheduledTask -TaskName "CariMutabakat"
Write-Host "Guncellendi ve yeniden baslatildi." -ForegroundColor Green
