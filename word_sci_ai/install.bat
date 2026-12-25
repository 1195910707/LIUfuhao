@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==========================================
echo   WordSciAI - 安装并注册 Word 顶部选项卡
echo ==========================================
echo.
powershell -ExecutionPolicy Bypass -File "%~dp0addin\build_and_register.ps1"
if errorlevel 1 (
    echo.
    echo [错误] 编译或注册失败，请检查上方报错信息。
    pause
    exit /b 1
)
echo.
echo [完成] 已注册 Word 顶部「SCI AI」选项卡！
echo 若 Word 当前已打开，请重启 Word 即可在顶部菜单看到「SCI AI」。
echo 也可直接双击 start_silent.vbs 启动侧边栏。
pause
