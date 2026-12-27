@echo off
setlocal
set "TOOL=outlook"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

if "%ANTIGRAVITY_APP_DATA_DIR%"=="" (
  set "ANTIGRAVITY_APP_DATA_DIR=%USERPROFILE%\.gemini\antigravity"
)

if not exist "%ANTIGRAVITY_APP_DATA_DIR%\bin" mkdir "%ANTIGRAVITY_APP_DATA_DIR%\bin" >nul 2>nul
if not exist "%ANTIGRAVITY_APP_DATA_DIR%\bin\%TOOL%.cmd" (
  (
    echo @echo off
    echo setlocal
    echo call "%~f0" %%*
    echo exit /b %%ERRORLEVEL%%
  ) > "%ANTIGRAVITY_APP_DATA_DIR%\bin\%TOOL%.cmd" 2>nul
)

set "PY_BIN="
where python >nul 2>nul
if not errorlevel 1 (
  set "PY_BIN=python"
) else if exist "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" (
  set "PY_BIN=%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
) else (
  echo error: Python 3 is required to run the outlook CLI. 1>&2
  exit /b 1
)

"%PY_BIN%" "%~dp0outlook.py" %*
exit /b %ERRORLEVEL%
