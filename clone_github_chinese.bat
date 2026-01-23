
@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在克隆 github-chinese 倉庫...
git clone https://github.com/maboloshi/github-chinese.git
if %errorlevel% equ 0 (
    echo.
    echo ========================================
    echo 克隆完成！
    echo.
    echo 倉庫位置：%~dp0github-chinese
    echo.
    echo 使用方式：
    echo 1. 安裝 Tampermonkey 擴充功能
    echo 2. 打開 Tampermonkey 管理面板
    echo 3. 點擊「新增腳本」
    echo 4. 複製 github-chinese 資料夾中的 main_zh-TW.user.js 內容
    echo    或直接使用 @require 引用 locals_zh-TW.js
    echo ========================================
) else (
    echo.
    echo 克隆失敗，請確認：
    echo 1. 已安裝 Git
    echo 2. 網路連線正常
)
pause
