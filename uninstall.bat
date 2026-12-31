@echo off
setlocal
title Locenvor Uninstall (Windows)

cd /d "%~dp0"
set "RC=0"

if not exist "install.py" goto :try_locenvor

set "PY_CMD="
where py >nul 2>&1
if errorlevel 1 goto :try_python
py -3 -c "import sys" >nul 2>&1
if errorlevel 1 goto :try_python
set "PY_CMD=py -3"
goto :run_install_py

:try_python
where python >nul 2>&1
if errorlevel 1 goto :try_locenvor
python -c "import sys" >nul 2>&1
if errorlevel 1 goto :try_locenvor
set "PY_CMD=python"

:run_install_py
%PY_CMD% install.py --uninstall %*
set "RC=%ERRORLEVEL%"
goto :done

:try_locenvor
where locenvor >nul 2>&1
if errorlevel 1 goto :cannot_uninstall
call locenvor --uninstall %*
set "RC=%ERRORLEVEL%"
goto :done

:cannot_uninstall
set "RC=1"
echo Could not find Python + install.py or the "locenvor" command.
echo Make sure uninstall.bat is inside the Locenvor-WindowsPort folder,
echo or run "locenvor --uninstall" in a terminal.
goto :end_pause

:done
echo.
if "%RC%"=="0" goto :end_pause
echo Uninstall exited with error code %RC%.

:end_pause
set "SKIP_PAUSE=0"
for %%A in (%*) do call :check_skip_pause "%%~A"
if "%SKIP_PAUSE%"=="0" pause
exit /b %RC%

:check_skip_pause
if /i "%~1"=="-y" set "SKIP_PAUSE=1"
if /i "%~1"=="--yes" set "SKIP_PAUSE=1"
exit /b 0
