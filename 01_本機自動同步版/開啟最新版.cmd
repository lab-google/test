@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>&1
if not errorlevel 1 (
  py -3 "%~dp0同步組織圖.py"
  pause
  exit /b
)
where python >nul 2>&1
if not errorlevel 1 (
  python "%~dp0同步組織圖.py"
  pause
  exit /b
)
echo 找不到 Python 3，請先安裝 Python 3（安裝時勾選 Add Python to PATH），再重新開啟此檔案。
pause
