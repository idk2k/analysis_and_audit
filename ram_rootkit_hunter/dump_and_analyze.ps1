#Requires -RunAsAdministrator
$ErrorActionPreference = "Stop"

$WorkDir   = $PSScriptRoot
$WinPmem   = Join-Path $WorkDir "go-winpmem_amd64_1.0-rc2_signed.exe"
$DumpFile  = Join-Path $WorkDir "physmem.raw"
$CacheDir  = Join-Path $WorkDir "cache"
$ReportDir = Join-Path $WorkDir "reports"
$ImageName = "vol3"

New-Item -ItemType Directory -Force -Path $CacheDir, $ReportDir | Out-Null

# 1. Снятие дампа ОЗУ
if (-not (Test-Path $DumpFile)) {
    if (-not (Test-Path $WinPmem)) {
        Write-Error "Не найден $WinPmem. Положите go-winpmem в папку со скриптом."
    }
    Write-Host "[1/4] Снимаем дамп ОЗУ в $DumpFile..." -ForegroundColor Cyan
    & $WinPmem -v acquire $DumpFile
    if ($LASTEXITCODE -ne 0) { Write-Error "Ошибка при снятии дампа." }

    # Проверка, что драйвер winpmem выгружен
    sc.exe query winpmem | Out-Null
    if ($LASTEXITCODE -eq 0) {
        Write-Host "Выгружаем службу winpmem..." -ForegroundColor Yellow
        & $WinPmem uninstall
    }
    Write-Host "Драйвер winpmem успешно выгружен." -ForegroundColor Green
} else {
    Write-Host "[1/4] Дамп $DumpFile уже существует, пропускаем снятие." -ForegroundColor Yellow
}

# 2. Сборка Docker-образа Volatility 3
Write-Host "[2/4] Проверяем/собираем Docker-образ $ImageName..." -ForegroundColor Cyan
docker build -t $ImageName $WorkDir

# Вспомогательная функция запуска плагинов
function Invoke-VolPlugin {
    param([string]$Plugin, [string]$OutFile, [string[]]$ExtraArgs = @())
    Write-Host "  -> Запуск $Plugin..." -ForegroundColor Gray
    $Target = Join-Path $ReportDir $OutFile
    docker run --rm -v "${WorkDir}:/data" $ImageName -s /data/cache -q -f /data/physmem.raw $Plugin @ExtraArgs > $Target
}

# 3. Прогон всех диагностических плагинов
Write-Host "[3/4] Запуск плагинов Volatility 3 (первый плагин скачает PDB-символы)..." -ForegroundColor Cyan

Invoke-VolPlugin "windows.info"                "01_info.txt"
Invoke-VolPlugin "windows.malware.psxview"     "02_psxview.txt"
Invoke-VolPlugin "windows.psscan"              "03_psscan.txt"
Invoke-VolPlugin "windows.pstree"              "04_pstree.txt"
Invoke-VolPlugin "windows.cmdline"             "05_cmdline.txt"
Invoke-VolPlugin "windows.netscan"             "06_netscan.txt"
Invoke-VolPlugin "windows.modules"             "07_modules.txt"
Invoke-VolPlugin "windows.driverscan"          "08_driverscan.txt"
Invoke-VolPlugin "windows.svcscan"             "09_svcscan.txt"
Invoke-VolPlugin "windows.callbacks"           "10_callbacks.txt"
Invoke-VolPlugin "windows.ssdt"                "11_ssdt.txt"
Invoke-VolPlugin "windows.malware.malfind"     "12_malfind.txt"
Invoke-VolPlugin "windows.ldrmodules"          "13_ldrmodules.txt"
Invoke-VolPlugin "windows.privileges"          "14_privileges.txt"
Invoke-VolPlugin "windows.registry.userassist" "15_userassist.txt"
Invoke-VolPlugin "windows.registry.printkey"   "16_run_keys.txt" @("--key", "Software\Microsoft\Windows\CurrentVersion\Run")

# 4. Автоматическая выжимка самого важного (фильтрация шума)
Write-Host "[4/4] Формируем отфильтрованные выжимки для быстрого анализа..." -ForegroundColor Cyan

# Только скрытые DLL (False False False без .mui/.nls/шрифтов)
Get-Content (Join-Path $ReportDir "13_ldrmodules.txt") |
    Where-Object { $_ -match '\bFalse\s+False\s+False\b' -and $_ -notmatch '\.(mui|nls|ttf|ttc|otf|dat|bin|winmd|etl|evtx|mun)\b' } |
    Out-File -Encoding utf8 (Join-Path $ReportDir "13_ldrmodules_filtered.txt")

# Только опасные включенные привилегии
Get-Content (Join-Path $ReportDir "14_privileges.txt") |
    Where-Object { $_ -match '\bPresent,Enabled\b' -and $_ -match '\b(SeDebugPrivilege|SeTakeOwnershipPrivilege|SeLoadDriverPrivilege|SeTcbPrivilege|SeBackupPrivilege|SeRestorePrivilege|SeImpersonatePrivilege)\b' } |
    Out-File -Encoding utf8 (Join-Path $ReportDir "14_privileges_filtered.txt")

# Только пути программ из UserAssist без дампов байтов
Get-Content (Join-Path $ReportDir "15_userassist.txt") |
    Where-Object { $_ -notmatch '^(Volatility|Hive|Offset|\s*$|[0-9a-f]{2}\s+[0-9a-f]{2})' -and $_ -match '(\.exe|\.lnk|\.msc|\.cpl|\.bat|\.cmd|\.ps1|UEME_)' } |
    Out-File -Encoding utf8 (Join-Path $ReportDir "15_userassist_filtered.txt")

Write-Host "`nГотово! Все отчеты сохранены в: $ReportDir" -ForegroundColor Green
Write-Host "Для очистки после анализа выполните: docker rmi vol3; docker builder prune -f" -ForegroundColor DarkGray
