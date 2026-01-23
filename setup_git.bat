@echo off
chcp 65001 >nul
echo 正在初始化 Git 倉庫...
cd /d "%~dp0"
git init
if %errorlevel% neq 0 (
    echo Git 初始化失敗，請確認已安裝 Git
    pause
    exit /b 1
)

echo.
echo 正在添加檔案到 Git...
git add .gitignore
git add README.md
git add requirements.txt
git add "APS郵件工具v05.py"
git add "greendb_ehs_checker_gui.py"
git add "convert_database_to_excel.py"
git add "create_version_info.py"
git add "檢查路徑.py"
git add "驗證Resource路徑.py"
git add "gemtek_banner.png.png"
git add "Resource\.gitkeep"
git add "Resource\ChatGPT Image 2025年7月21日 上午09_42_25.png"
git add "setup_git.bat"
git add "push_to_github.bat"
git add "README_打包說明.md"
git add "GitHub設置指南.md"
git add "GitHub權限控管指南.md"
git add "使用說明.txt"
git add "聊天室通知功能使用說明.md"
git add "打包說明.md"
git add "錯誤分析報告.md"
git add "防毒軟體誤報解決方案.md"

echo.
echo 正在創建初始提交...
git commit -m "Initial commit: APS郵件工具專案"

echo.
echo ========================================
echo Git 倉庫初始化完成！
echo.
echo 接下來請執行以下步驟：
echo.
echo 1. 在 GitHub 上創建新倉庫（建議設為 Private）
echo 2. 執行 push_to_github.bat 或手動執行以下命令：
echo.
echo    git remote add origin https://github.com/你的用戶名/倉庫名稱.git
echo    git branch -M main
echo    git push -u origin main
echo.
echo ========================================
pause
