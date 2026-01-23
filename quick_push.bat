@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 正在設置遠端倉庫...
git remote remove origin 2>nul
git remote add origin https://github.com/Aska0606/aps-mail-tool.git

echo.
echo 正在檢查分支名稱...
git branch -M main 2>nul

echo.
echo 正在推送程式碼到 GitHub...
echo.
echo 注意：如果要求輸入認證資訊：
echo - 用戶名：輸入你的 GitHub 用戶名
echo - 密碼：輸入 Personal Access Token（不是 GitHub 密碼）
echo.
git push -u origin main

if %errorlevel% equ 0 (
    echo.
    echo ========================================
    echo 成功推送到 GitHub！
    echo 倉庫地址：https://github.com/Aska0606/aps-mail-tool
    echo ========================================
) else (
    echo.
    echo ========================================
    echo 推送失敗
    echo.
    echo 如果尚未設置 Personal Access Token：
    echo 1. 前往：https://github.com/settings/tokens
    echo 2. 點擊 "Generate new token" ^> "Generate new token (classic)"
    echo 3. 選擇權限：至少勾選 "repo"
    echo 4. 生成後複製 Token
    echo 5. 重新執行此腳本，在密碼處貼上 Token
    echo ========================================
)

pause
