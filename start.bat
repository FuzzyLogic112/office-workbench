@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo [错误] 未检测到 Python，请先安装 Python 3.11 或以上版本。
  pause
  exit /b 1
)
echo 正在启动 OfficeWorkbench（织办工作台）纯离线本地服务...
python -m office_workbench.cli.main serve --host 127.0.0.1 --port 8765
pause
