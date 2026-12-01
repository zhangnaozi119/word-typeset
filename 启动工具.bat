@echo off
cd /d "%~dp0"
setlocal EnableExtensions
set PORT=8080
set URL=http://127.0.0.1:%PORT%
set PY=python
where python >nul 2>&1
if errorlevel 1 (
  where py >nul 2>&1
  if not errorlevel 1 set PY=py -3
)
%PY% -c "print(1)" >nul 2>&1
if errorlevel 1 (
  echo [错误] 未找到 Python。请安装 Python 3.10+ 并勾选 Add Python to PATH。
  pause
  goto :eof
)
echo 正在检查依赖...
%PY% -c "import docx, flask, win32com" >nul 2>&1
if errorlevel 1 (
  echo 首次运行：安装 python-docx / flask / pywin32 ...
  %PY% -m pip install -q --disable-pip-version-check python-docx flask pywin32
)
echo.
echo 自动排版工作台已启动：%URL%
echo 用法：选排版类型 - 拖入 Word - 自动下载带时间戳的新版
echo 停止：关闭本窗口，或双击 停止服务.bat
echo.
powershell -NoProfile -Command "Start-Sleep -Seconds 2; Start-Process '%URL%'" >nul 2>&1
%PY% app.py
