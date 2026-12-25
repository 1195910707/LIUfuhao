@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==================================================
echo   WebMath2Word 一键依赖安装脚本
echo ==================================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先安装 Python 3.9+ 并勾选 Add to PATH：
    echo        https://www.python.org/downloads/
    pause
    exit /b 1
)

where node >nul 2>nul
if errorlevel 1 (
    echo [错误] 未检测到 Node.js，请先安装 Node.js (LTS)：
    echo        https://nodejs.org/
    pause
    exit /b 1
)

echo [1/2] 正在安装 Python 依赖...
python -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 (
    echo [错误] Python 依赖安装失败，请检查网络或 pip 配置。
    pause
    exit /b 1
)

echo.
echo [2/2] 正在安装 Node.js 公式引擎 (temml)...
call npm install
if errorlevel 1 (
    echo [错误] npm install 失败，请检查网络。
    pause
    exit /b 1
)

echo.
echo ==================================================
echo   安装完成！
echo   1. 双击 start_silent.vbs 即可无黑框启动到托盘
echo   2. Chrome/Edge 扩展管理页开启「开发者模式」，
echo      加载本目录下的 browser_extension 文件夹即可双击网页公式
echo ==================================================
pause
