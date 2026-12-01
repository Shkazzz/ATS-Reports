@echo off
setlocal EnableExtensions DisableDelayedExpansion
pushd "%~dp0" || exit /b 1

py -3.13 --version >nul 2>&1
if not errorlevel 1 goto python313
py -3 --version >nul 2>&1
if not errorlevel 1 goto launcher
python --version >nul 2>&1
if not errorlevel 1 goto python_path

echo Python was not found. Install Python 3.13 for Windows.
set "ATS_ACTIVATE_STATUS=1"
goto finish

:python313
py -3.13 "%~dp0issue_ats_license.py" interactive
set "ATS_ACTIVATE_STATUS=%ERRORLEVEL%"
goto finish

:launcher
py -3 "%~dp0issue_ats_license.py" interactive
set "ATS_ACTIVATE_STATUS=%ERRORLEVEL%"
goto finish

:python_path
python "%~dp0issue_ats_license.py" interactive

set "ATS_ACTIVATE_STATUS=%ERRORLEVEL%"
:finish
popd
pause
exit /b %ATS_ACTIVATE_STATUS%
