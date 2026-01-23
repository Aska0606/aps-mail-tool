# APS郵件工具 - PowerShell 打包腳本
# 編碼：UTF-8

$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "APS郵件工具 - 快速打包" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# 切換到腳本所在目錄
$scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptPath

# 檢查必要檔案
Write-Host "[1/3] 檢查必要檔案..." -ForegroundColor Yellow
if (-not (Test-Path "APS郵件工具v05.py")) {
    Write-Host "[錯誤] 找不到 APS郵件工具v05.py" -ForegroundColor Red
    Read-Host "按 Enter 鍵結束"
    exit 1
}

if (-not (Test-Path "Resource")) {
    Write-Host "[錯誤] 找不到 Resource 資料夾" -ForegroundColor Red
    Read-Host "按 Enter 鍵結束"
    exit 1
}

# 清理舊檔案
Write-Host "[2/3] 清理舊的打包檔案..." -ForegroundColor Yellow
if (Test-Path "build") {
    Remove-Item -Path "build" -Recurse -Force -ErrorAction SilentlyContinue
}
if (Test-Path "dist") {
    Remove-Item -Path "dist" -Recurse -Force -ErrorAction SilentlyContinue
}

# 開始打包
Write-Host "[3/3] 開始打包（這可能需要幾分鐘，請耐心等待）..." -ForegroundColor Yellow
Write-Host ""

# 直接執行 pyinstaller
& pyinstaller --clean --noconfirm APS郵件工具.spec

if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "[錯誤] 打包失敗！" -ForegroundColor Red
    Write-Host "請檢查上方的錯誤訊息" -ForegroundColor Red
    Read-Host "按 Enter 鍵結束"
    exit 1
}

# 檢查打包結果
Write-Host ""
Write-Host "檢查打包結果..." -ForegroundColor Yellow
if (Test-Path "dist\APS郵件工具\APS郵件工具.exe") {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "[成功] 打包完成！" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "執行檔位置: dist\APS郵件工具\APS郵件工具.exe" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "注意事項：" -ForegroundColor Yellow
    Write-Host "1. 請將整個 dist\APS郵件工具\ 資料夾一起分發"
    Write-Host "2. Resource 資料夾已自動包含在內"
    Write-Host "3. 首次執行可能較慢（解壓縮臨時檔案）"
    Write-Host ""
} else {
    Write-Host "[警告] 找不到執行檔，請檢查 dist 資料夾" -ForegroundColor Yellow
}

Read-Host "按 Enter 鍵結束"
