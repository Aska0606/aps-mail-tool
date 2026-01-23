# PowerShell Build Script
# Usage: .\打包.ps1

$ErrorActionPreference = "Stop"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "APS Mail Tool - Build Script" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Check if Resource folder exists
if (-not (Test-Path "Resource")) {
    Write-Host "[Error] Resource folder not found!" -ForegroundColor Red
    Write-Host "Please ensure Resource folder exists in current directory." -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "[1/4] Cleaning old build files..." -ForegroundColor Yellow
if (Test-Path "build") {
    Remove-Item -Path "build" -Recurse -Force
}
if (Test-Path "dist") {
    Remove-Item -Path "dist" -Recurse -Force
}
Write-Host "Cleanup completed" -ForegroundColor Green
Write-Host ""

Write-Host "[2/4] Starting build (using English name to avoid encoding issues)..." -ForegroundColor Yellow
pyinstaller "APS郵件工具.spec" --clean
if ($LASTEXITCODE -ne 0) {
    Write-Host "[Error] Build failed!" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}
Write-Host ""

Write-Host "[3/4] Checking build results..." -ForegroundColor Yellow
if (Test-Path "dist\APSMailTool\APSMailTool.exe") {
    Write-Host "[Success] Found executable: dist\APSMailTool\APSMailTool.exe" -ForegroundColor Green
} else {
    Write-Host "[Error] Executable not found!" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "[4/4] Renaming to Chinese name..." -ForegroundColor Yellow
# Create Chinese name directory
$chineseDir = "dist\APS郵件工具"
if (-not (Test-Path $chineseDir)) {
    New-Item -ItemType Directory -Path $chineseDir -Force | Out-Null
}

# Copy executable
Copy-Item -Path "dist\APSMailTool\APSMailTool.exe" -Destination "$chineseDir\APS郵件工具.exe" -Force
Write-Host "[Done] Copied executable" -ForegroundColor Green

# Copy _internal folder
if (Test-Path "dist\APSMailTool\_internal") {
    Copy-Item -Path "dist\APSMailTool\_internal" -Destination "$chineseDir\_internal" -Recurse -Force
    Write-Host "[Done] Copied _internal folder" -ForegroundColor Green
} else {
    Write-Host "[Warning] _internal folder not found!" -ForegroundColor Yellow
}

# Copy Resource folder
if (Test-Path "dist\APSMailTool\Resource") {
    Copy-Item -Path "dist\APSMailTool\Resource" -Destination "$chineseDir\Resource" -Recurse -Force
    Write-Host "[Done] Copied Resource folder" -ForegroundColor Green
} else {
    Write-Host "[Warning] Resource folder not found, please check .spec file configuration" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Build completed!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Output directory: dist\APS郵件工具\" -ForegroundColor White
Write-Host "Executable: dist\APS郵件工具\APS郵件工具.exe" -ForegroundColor White
Write-Host ""
Read-Host "Press Enter to exit"
