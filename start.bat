@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo =============================================
echo    OTA机票价格分析 - Web可视化看板
echo    启动中，请稍候...
echo =============================================
echo.
start http://127.0.0.1:5000
".venv\Scripts\python.exe" dashboard.py
pause
