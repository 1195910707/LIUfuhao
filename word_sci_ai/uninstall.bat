@echo off
chcp 65001 >nul
cd /d "%~dp0"
powershell -ExecutionPolicy Bypass -File "%~dp0addin\unregister.ps1"
echo 已从当前用户注销 WordSciAI 选项卡。
pause
