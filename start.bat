@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist "%~dp0node_modules\temml" (
    echo [提示] 尚未安装依赖，请先双击运行 install.bat！
    pause
    exit /b 1
)

if exist "%~dp0.venv\Scripts\python.exe" (
    "%~dp0.venv\Scripts\python.exe" "%~dp0app.py"
) else if defined WEBMATH2WORD_PYTHON (
    "%WEBMATH2WORD_PYTHON%" "%~dp0app.py"
) else (
    python "%~dp0app.py"
)
if errorlevel 1 pause
