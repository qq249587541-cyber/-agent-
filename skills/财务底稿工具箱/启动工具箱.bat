@echo off
chcp 65001 >nul
echo 正在启动财务底稿工具箱...
cd /d "%~dp0"
python -c "from scripts.financial_toolkit import run_toolkit_gui; run_toolkit_gui()"
if errorlevel 1 (
    echo.
    echo 启动失败，请检查 Python 环境
    pause
)
