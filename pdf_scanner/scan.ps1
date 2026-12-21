param (
    [Parameter(Mandatory=$true, HelpMessage="Specify path to the PDF file")]
    [string]$FilePath
)

if (-not (Test-Path $FilePath)) {
    Write-Host "[ERROR] File not found: $FilePath" -ForegroundColor Red
    exit 1
}

$FileName = Split-Path $FilePath -Leaf
$RootDir = $PSScriptRoot

$ScanCopy = "$RootDir\pdf-scan\$FileName"
$JbigCopy = "$RootDir\pdf-jbig2-decoder\$FileName"

Write-Host "`n==========================================" -ForegroundColor Cyan
Write-Host " PDF SECURITY AUDIT: $FileName" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Cyan

try {
    # --- STEP 1: pdf-scan ---
    Write-Host "`n[1/2] Building and running pdf-scan (structure & scripts)..." -ForegroundColor Yellow
    Copy-Item -Path $FilePath -Destination $ScanCopy -Force
    docker build --build-arg PDF_FILE="$FileName" -t pdf-scanner "$RootDir\pdf-scan" | Out-Null
    Remove-Item $ScanCopy -Force -ErrorAction SilentlyContinue

    docker run --rm --name pdf-scanner-run --network none pdf-scanner

    # --- STEP 2: pdf-jbig2-decoder ---
    Write-Host "`n[2/2] Building and running pdf-jbig2-decoder (image streams)..." -ForegroundColor Yellow
    Copy-Item -Path $FilePath -Destination $JbigCopy -Force
    docker build --build-arg PDF_FILE="$FileName" -t pdf-jbig2-audit "$RootDir\pdf-jbig2-decoder" | Out-Null
    Remove-Item $JbigCopy -Force -ErrorAction SilentlyContinue

    docker run --rm --name pdf-jbig2-run --network none pdf-jbig2-audit
}
finally {
    # This block ALWAYS executes on completion, error, or Ctrl+C interrupt
    Write-Host "`n[CLEANUP] Stopping containers and removing all temporary data..." -ForegroundColor Magenta

    # 1. Remove temporary PDF copies if interrupted before build finished
    if (Test-Path $ScanCopy) { Remove-Item $ScanCopy -Force -ErrorAction SilentlyContinue }
    if (Test-Path $JbigCopy) { Remove-Item $JbigCopy -Force -ErrorAction SilentlyContinue }

    # 2. Force stop and remove running containers
    docker rm -f pdf-scanner-run pdf-jbig2-run 2>$null | Out-Null

    # 3. Remove images containing the PDF
    docker rmi -f pdf-scanner pdf-jbig2-audit 2>$null | Out-Null

    # 4. Prune Docker build cache
    docker builder prune -f 2>$null | Out-Null

    Write-Host "[DONE] Cleanup complete. System is clean.`n" -ForegroundColor Green
}
