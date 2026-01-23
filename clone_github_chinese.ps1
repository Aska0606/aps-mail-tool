# GitHub 中文化插件克隆腳本
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptPath

Write-Host "正在克隆 github-chinese 倉庫..." -ForegroundColor Cyan

try {
    git clone https://github.com/maboloshi/github-chinese.git
    
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "克隆完成！" -ForegroundColor Green
    Write-Host ""
    Write-Host "倉庫位置：$scriptPath\github-chinese" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "使用方式：" -ForegroundColor Cyan
    Write-Host "1. 安裝 Tampermonkey 擴充功能"
    Write-Host "2. 打開 Tampermonkey 管理面板"
    Write-Host "3. 點擊「新增腳本」"
    Write-Host "4. 複製 github-chinese 資料夾中的 main_zh-TW.user.js 內容"
    Write-Host "   或直接使用 @require 引用 locals_zh-TW.js"
    Write-Host "========================================" -ForegroundColor Green
}
catch {
    Write-Host ""
    Write-Host "克隆失敗，請確認：" -ForegroundColor Red
    Write-Host "1. 已安裝 Git" -ForegroundColor Yellow
    Write-Host "2. 網路連線正常" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "錯誤訊息：$_" -ForegroundColor Red
}

Write-Host ""
Write-Host "按任意鍵繼續..."
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
