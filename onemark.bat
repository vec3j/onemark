@echo off
setlocal
set "PY=%USERPROFILE%\anaconda3\python.exe"
if not exist "%PY%" (
  where python >nul 2>nul
  if errorlevel 1 (
    echo Python not found. Install Python 3, or edit PY in this file.
    pause
    exit /b 1
  )
  set "PY=python"
)
"%PY%" "%~dp0onemark.py" --hold %*
endlocal
