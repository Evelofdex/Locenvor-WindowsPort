@echo off
setlocal
title Locenvor Setup (Windows)

cd /d "%~dp0"

set "PY_CMD="
set "RC=0"

where py >nul 2>&1
if errorlevel 1 goto :try_python
py -3 -c "import sys" >nul 2>&1
if errorlevel 1 goto :try_python
set "PY_CMD=py -3"
goto :run_installer

:try_python
where python >nul 2>&1
if errorlevel 1 goto :python_missing
python -c "import sys" >nul 2>&1
if errorlevel 1 goto :python_missing
set "PY_CMD=python"
goto :run_installer

:python_missing
set "RC=1"
echo Python 3.11+ was not found on this computer.
echo.
where winget >nul 2>&1
if errorlevel 1 goto :manual_python
set "INSTALL_PY="
set /p INSTALL_PY="Install Python 3.12 via winget now? [Y/n]: "
if not defined INSTALL_PY set "INSTALL_PY=y"
if /i not "%INSTALL_PY%"=="y" goto :manual_python
winget install --id Python.Python.3.12 -e --source winget --accept-package-agreements --accept-source-agreements
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" goto :manual_python
echo Python installation finished.
echo Please close this window and double-click setup.bat again.
goto :end_pause

:manual_python
echo Please install Python 3.12 from https://www.python.org/downloads/
echo Make sure to check "Add python.exe to PATH" during installation.
goto :end_pause

:run_installer
%PY_CMD% install.py %*
set "RC=%ERRORLEVEL%"
echo.
if "%RC%"=="0" goto :install_ok
echo Setup exited with error code %RC%.
goto :end_pause

:install_ok
echo Setup finished. You can now open Locenvor from the Start Menu / Windows Search,
echo or run "locenvor" in a new terminal window.

:end_pause
set "SKIP_PAUSE=0"
for %%A in (%*) do call :check_skip_pause "%%~A"
if "%SKIP_PAUSE%"=="0" pause
exit /b %RC%

:check_skip_pause
if /i "%~1"=="-y" set "SKIP_PAUSE=1"
if /i "%~1"=="--yes" set "SKIP_PAUSE=1"
exit /b 0
