@echo off
setlocal
title Locenvor Update (Windows)

cd /d "%~dp0"
set "RC=0"

if not exist ".git" goto :find_python
where git >nul 2>&1
if errorlevel 1 goto :find_python
echo Pulling latest changes from Git...
git pull --ff-only
if errorlevel 1 echo Warning: git pull did not succeed; updating from local folder files.
echo.

:find_python
set "PY_CMD="
where py >nul 2>&1
if errorlevel 1 goto :try_python
py -3 -c "import sys" >nul 2>&1
if errorlevel 1 goto :try_python
set "PY_CMD=py -3"
goto :run_update

:try_python
where python >nul 2>&1
if errorlevel 1 goto :python_missing
python -c "import sys" >nul 2>&1
if errorlevel 1 goto :python_missing
set "PY_CMD=python"
goto :run_update

:python_missing
set "RC=1"
echo Python 3.11+ was not found on this computer.
echo Run setup.bat first, or install Python 3.12 from https://www.python.org/downloads/
goto :end_pause

:run_update
%PY_CMD% install.py %*
set "RC=%ERRORLEVEL%"
echo.
if "%RC%"=="0" goto :update_ok
echo Update exited with error code %RC%.
goto :end_pause

:update_ok
echo Update finished. Your existing .venv, config, and logs were preserved.

:end_pause
set "SKIP_PAUSE=0"
for %%A in (%*) do call :check_skip_pause "%%~A"
if "%SKIP_PAUSE%"=="0" pause
exit /b %RC%

:check_skip_pause
if /i "%~1"=="-y" set "SKIP_PAUSE=1"
if /i "%~1"=="--yes" set "SKIP_PAUSE=1"
exit /b 0
