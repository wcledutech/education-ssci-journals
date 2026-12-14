@echo off
chcp 65001 >nul
echo ============================================================
echo   教育学 SSCI 期刊指标网站 —— 季度 Excel 一键同步更新工具
echo ============================================================
echo.
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

if exist "D:\Python312\python.exe" (
    "D:\Python312\python.exe" "%~dp0sync_excel_to_web.py" %*
) else (
    python "%~dp0sync_excel_to_web.py" %*
)

if %errorlevel% neq 0 (
    echo.
    echo [错误] 同步失败，请检查 Python 或 openpyxl 是否已安装，或 Excel 是否被占用。
    pause
    exit /b 1
)

echo.
echo [成功] 网页数据 journals_data.js 已更新完毕！
echo        现在直接双击打开 index.html 即可查看最新季度数据。
echo.
pause
