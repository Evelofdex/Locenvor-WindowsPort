@echo off
setlocal
title Locenvor Setup (Windows)

cd /d "%~dp0"

set "PY_CMD="
where py >nul 2>&1
if %ERRORLEVEL%==0 (
  py -3 --version >nul 2>&1
  if %ERRORLEVEL%==0 set "PY_CMD=py -3"
)

if not defined PY_CMD (
  where python >nul 2>&1
  if %ERRORLEVEL%==0 (
    python --version >nul 2>&1
    if %ERRORLEVEL%==0 set "PY_CMD=python"
  )
)

if not defined PY_CMD (
  set "RC=1"
  echo Python 3.11+ was not found on this computer.
  echo.
  where winget >nul 2>&1
  if %ERRORLEVEL%==0 (
    set /p INSTALL_PY="Install Python 3.12 via winget now? [Y/n]: "
    if /i "%INSTALL_PY%"=="" set "INSTALL_PY=y"
    if /i "%INSTALL_PY%"=="y" (
      winget install --id Python.Python.3.12 -e --accept-package-agreements --accept-source-agreements
      echo.
      echo Python installation finished.
      echo Please close this window and double-click setup.bat again.
      goto :end_pause
    )
  )
  echo Please install Python 3.12 from https://www.python.org/downloads/
  echo (Check "Add python.exe to PATH" during installation.)
  goto :end_pause
)

%PY_CMD% install.py %*
set "RC=%ERRORLEVEL%"

echo.
if %RC%==0 (
  echo Setup finished. You can now open Locenvor from the Start Menu / Windows Search,
  echo or run "locenvor" in a new terminal window.
) else (
  echo Setup exited with error code %RC%.
)

:end_pause
set "SKIP_PAUSE=0"
for %%A in (%*) do (
  if /i "%%~A"=="-y" set "SKIP_PAUSE=1"
  if /i "%%~A"=="--yes" set "SKIP_PAUSE=1"
)
if "%SKIP_PAUSE%"=="0" pause
exit /b %RC%
