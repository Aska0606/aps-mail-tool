@echo off
chcp 65001 >nul
echo ========================================
echo GitHub 推送腳本
echo ========================================
echo.

cd /d "%~dp0"

echo 請輸入 GitHub 倉庫 URL
echo 例如：https://github.com/username/repo.git
echo.
set /p REPO_URL=倉庫 URL: 

if "%REPO_URL%"=="" (
    echo.
    echo 錯誤：未輸入倉庫 URL
    pause
    exit /b 1
)

echo.
echo 正在設置遠端倉庫...
git remote remove origin 2>nul
git remote add origin "%REPO_URL%"
if %errorlevel% neq 0 (
    echo 錯誤：無法設置遠端倉庫
    pause
    exit /b 1
)

echo.
echo 正在檢查分支名稱...
git branch -M main 2>nul

echo.
echo 正在推送程式碼到 GitHub...
echo 注意：如果要求輸入認證資訊，請使用 Personal Access Token
echo.
git push -u origin main

if %errorlevel% equ 0 (
    echo.
    echo ========================================
    echo 成功推送到 GitHub！
    echo ========================================
) else (
    echo.
    echo ========================================
    echo 推送失敗，請檢查：
    echo 1. GitHub 倉庫 URL 是否正確
    echo 2. 是否已設置 GitHub 認證（Personal Access Token）
    echo 3. 是否有推送權限
    echo.
    echo 如果尚未設置認證，請：
    echo - 在 GitHub Settings ^> Developer settings ^> Personal access tokens 創建 Token
    echo - 或在推送時輸入用戶名和 Token（密碼處輸入 Token）
    echo ========================================
)

pause
