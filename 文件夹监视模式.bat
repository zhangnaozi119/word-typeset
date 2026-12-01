@echo off
cd /d "%~dp0"
set PY=python
where python >nul 2>&1
if errorlevel 1 (
  where py >nul 2>&1
  if not errorlevel 1 set PY=py -3
)
echo 把 .docx 丢进 inbox 文件夹即自动排版，结果写入 out 文件夹。按 Ctrl+C 退出。
echo.
%PY% typeset.py --watch inbox
pause
