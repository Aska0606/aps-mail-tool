@echo off
chcp 65001 >nul
echo ========================================
echo 检查打包后的文件大小
echo ========================================
echo.

cd /d "%~dp0"

if exist "dist\APS郵件工具" (
    echo 文件结构:
    echo.
    dir "dist\APS郵件工具" /s /-c | findstr /i "File(s) Dir"
    echo.
    echo.
    echo 主要文件大小:
    echo.
    if exist "dist\APS郵件工具\APS郵件工具.exe" (
        for %%A in ("dist\APS郵件工具\APS郵件工具.exe") do (
            echo APS郵件工具.exe: %%~zA 字节
        )
    )
    echo.
    echo _internal文件夹大小:
    if exist "dist\APS郵件工具\_internal" (
        for /f "tokens=3" %%A in ('dir /s /-c "dist\APS郵件工具\_internal" ^| findstr /i "File(s)"') do (
            echo 总计: %%A 字节
        )
    )
    echo.
    echo 最大的文件夹（前10个）:
    echo.
    powershell -Command "Get-ChildItem -Path 'dist\APS郵件工具\_internal' -Directory -ErrorAction SilentlyContinue | ForEach-Object { $size = (Get-ChildItem $_.FullName -Recurse -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum; [PSCustomObject]@{Name=$_.Name; Size=$size} } | Sort-Object Size -Descending | Select-Object -First 10 | Format-Table -AutoSize"
) else (
    echo 错误: 未找到打包后的文件
    echo 请先执行打包: pyinstaller build_exe.spec
)

echo.
pause

