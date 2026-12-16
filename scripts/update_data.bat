@echo off
setlocal enabledelayedexpansion
title 通时通次 每日数据更新
set "PYTHONIOENCODING=gbk:replace"
set "PYTHONUTF8=0"

set "PYEXE="
for %%P in (
  "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
  "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
  "C:/Python312/python.exe"
  "C:/Python311/python.exe"
) do (
  if exist %%P if not defined PYEXE set "PYEXE=%%~P"
)
if not defined PYEXE (
  for /f "delims=" %%P in ('where python 2^>nul') do (
    if not defined PYEXE set "PYEXE=%%P"
  )
)
if not defined PYEXE (
  echo.
  echo   [错误] 没有找到 Python，无法运行。
  echo   请安装 Python 3.11 及以上版本，并 pip install -r requirements.txt
  echo.
  pause
  exit /b 1
)

echo   使用 Python: !PYEXE!
echo.
"!PYEXE!" "%~dp0..\src\run.py" %*
if errorlevel 1 (
  echo.
  echo   运行出错，请把上面的提示截图反馈。
  pause
)
