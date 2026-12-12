@echo off
setlocal
chcp 65001 >nul
title RTL and Vazir Tool - Word / PowerPoint

set "PY=python"
where python >nul 2>nul
if errorlevel 1 (
  where py >nul 2>nul
  if errorlevel 1 (
    echo Python was not found.
    echo Please install Python 3 from https://www.python.org/downloads/
    echo and enable "Add python.exe to PATH" during setup.
    pause
    exit /b 1
  )
  set "PY=py"
)

%PY% -c "import lxml" >nul 2>nul
if errorlevel 1 (
  echo Installing required package ^(lxml^) - one time only...
  %PY% -m pip install lxml
)

%PY% "%~dp0rtl_tool.py" %*

echo.
pause
