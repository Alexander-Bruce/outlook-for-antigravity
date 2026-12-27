@echo off
setlocal EnableDelayedExpansion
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
set "PY_EXTRA="

where python >nul 2>nul
if not errorlevel 1 (
  python -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>nul
  if not errorlevel 1 set "PY_BIN=python"
)

if "%PY_BIN%"=="" (
  where py >nul 2>nul
  if not errorlevel 1 (
    py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>nul
    if not errorlevel 1 (
      set "PY_BIN=py"
      set "PY_EXTRA=-3"
    )
  )
)

if "%PY_BIN%"=="" (
  for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
    if exist "%%~fD\python.exe" set "PY_BIN=%%~fD\python.exe"
  )
)

if "%PY_BIN%"=="" (
  echo error: Python 3.9+ is required to run the outlook CLI. 1>&2
  exit /b 1
)

if defined PY_EXTRA (
  "%PY_BIN%" %PY_EXTRA% "%~dp0outlook.py" %*
) else (
  "%PY_BIN%" "%~dp0outlook.py" %*
)
exit /b %ERRORLEVEL%
