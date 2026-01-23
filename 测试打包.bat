@echo off
chcp 65001 >nul
echo 测试打包配置...
echo.

cd /d "%~dp0"

echo 检查文件...
if not exist "APS郵件工具v05.py" (
    echo 错误: 找不到主程序文件
    pause
    exit /b 1
)

if not exist "build_exe.spec" (
    echo 错误: 找不到打包配置文件
    pause
    exit /b 1
)

echo 文件检查通过
echo.
echo 准备打包...
echo 执行命令: pyinstaller build_exe.spec
echo.

pyinstaller build_exe.spec

echo.
if exist "dist\APS郵件工具.exe" (
    echo ========================================
    echo 打包成功！
    echo ========================================
    echo 可执行文件: dist\APS郵件工具.exe
    echo.
    echo 是否要测试运行？(Y/N)
    set /p test="> "
    if /i "%test%"=="Y" (
        echo 启动程序...
        start "" "dist\APS郵件工具.exe"
    )
) else (
    echo ========================================
    echo 打包失败，请检查错误信息
    echo ========================================
)

pause

