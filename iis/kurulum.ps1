# Cari Mutabakat - Windows sunucu kurulumu
# Yönetici olarak açılmış PowerShell'de, uygulama klasörünün içindeki iis klasöründen çalıştırın:
#   powershell -ExecutionPolicy Bypass -File .\iis\kurulum.ps1
$ErrorActionPreference = "Stop"
$AppDir = Split-Path -Parent $PSScriptRoot
Set-Location $AppDir
Write-Host "Uygulama klasoru: $AppDir"

if (-not (Test-Path ".env")) {
    Copy-Item ".env.ornek" ".env"
    Write-Host ".env olusturuldu. Not Defteri ile doldurun (DINLEME_ADRESI=127.0.0.1 satirini ekleyin), sonra bu betigi tekrar calistirin." -ForegroundColor Yellow
    notepad ".env"; exit
}

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    Write-Host "Python bulunamadi. https://www.python.org adresinden 'Install for all users' ve 'Add to PATH' secerek kurun." -ForegroundColor Red; exit 1
}
$py = (Get-Command python).Source
if (-not (Test-Path ".venv")) { & $py -m venv .venv }
& ".venv\Scripts\python.exe" -m pip install --upgrade pip -q
& ".venv\Scripts\python.exe" -m pip install -r requirements.txt -q
New-Item -ItemType Directory -Force -Path "$AppDir\veri" | Out-Null

# Sunucu acilinca otomatik baslayan, cokerse yeniden baslayan gorev
$TaskName = "CariMutabakat"
$action   = New-ScheduledTaskAction -Execute "$AppDir\.venv\Scripts\python.exe" -Argument "app.py" -WorkingDirectory $AppDir
$trigger  = New-ScheduledTaskTrigger -AtStartup
$settings = New-ScheduledTaskSettingsSet -RestartCount 999 -RestartInterval (New-TimeSpan -Minutes 1) `
            -ExecutionTimeLimit ([TimeSpan]::Zero) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
$principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal | Out-Null
Start-ScheduledTask -TaskName $TaskName
Start-Sleep -Seconds 5

try {
    $r = Invoke-WebRequest "http://127.0.0.1:5000/giris" -UseBasicParsing -TimeoutSec 10
    Write-Host "Uygulama calisiyor (http://127.0.0.1:5000). Simdi IIS sitesini kurun (KURULUM.md - IIS bolumu)." -ForegroundColor Green
} catch {
    Write-Host "Uygulama yanit vermedi. Kontrol icin: cd $AppDir; .venv\Scripts\python app.py" -ForegroundColor Red
}
