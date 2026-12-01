@echo off
setlocal EnableExtensions DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
set "PYLAUNCHER_ALLOW_INSTALL="
set "PYTHON_MANAGER_AUTOMATIC_INSTALL=false"
set "ATS_BUILD_COMPACT=0"
set "ATS_BUILD_NAME=ATS_Reports"
if /i "%~1"=="--compact" (
    set "ATS_BUILD_COMPACT=1"
    set "ATS_BUILD_NAME=ATS_Reports_Compact"
    shift
)

if not exist "ats_license_public.bin" (
    echo Missing ats_license_public.bin. Provision the licence keys as described in README.md.
    goto failed
)

if not "%~1"=="" goto explicit_python
for %%V in (3.13 3.12 3.11 3.10) do (
    call :probe py -%%V
    if not errorlevel 1 goto runtime_found
)
call :probe python
if not errorlevel 1 goto runtime_found
call :probe python3
if not errorlevel 1 goto runtime_found
goto no_python

:explicit_python
call :probe "%~1"
if errorlevel 1 goto no_python

:runtime_found
echo [1/3] Using Python:
"%ATS_PY_EXE%" %ATS_PY_TAG% -c "import sys; print(sys.version.split()[0]); print(sys.executable)"
set "ATS_BUILD_ENV=.venv-ats-build-%ATS_PY_TAG:-=%"
if not defined ATS_PY_TAG set "ATS_BUILD_ENV=.venv-ats-build-local"

"%ATS_PY_EXE%" %ATS_PY_TAG% -m venv "%ATS_BUILD_ENV%"
if errorlevel 1 goto venv_failed
set "ATS_BUILD_PY=%ATS_BUILD_ENV%\Scripts\python.exe"
"%ATS_BUILD_PY%" -c "%ATS_PY_PROBE%"
if errorlevel 1 goto venv_failed

echo [2/3] Installing build dependencies...
"%ATS_BUILD_PY%" -m pip install -r requirements-build.txt
if errorlevel 1 goto pip_failed

echo [3/3] Building %ATS_BUILD_NAME%.exe...
"%ATS_BUILD_PY%" -m PyInstaller --noconfirm --clean ats_reports.spec
if errorlevel 1 goto pack_failed
"%ATS_BUILD_PY%" verify_exe.py "dist\%ATS_BUILD_NAME%.exe" %ATS_BUILD_COMPACT%
if errorlevel 1 goto pack_failed
echo Build complete: dist\%ATS_BUILD_NAME%.exe
popd
exit /b 0

:no_python
echo No compatible Python found. Use standard CPython 3.10-3.13 Windows x64 with Tcl/Tk and pip.
where py >nul 2>&1
if not errorlevel 1 py -0p
echo Install Python 3.13 x64 from https://www.python.org/downloads/windows/
echo Or specify an existing interpreter: build_exe.cmd "C:\Path\To\python.exe"
goto failed

:venv_failed
echo Could not create or validate "%ATS_BUILD_ENV%". Check Python Tcl/Tk and pip, and write access to this folder.
goto failed

:pip_failed
echo Dependency installation failed. See the pip error above for the package or network cause.
goto failed

:pack_failed
echo Build or verification failed for dist\%ATS_BUILD_NAME%.exe. See the error above.
goto failed

:failed
popd
exit /b 1

:probe
set "ATS_PY_PROBE=import sys, sysconfig, tkinter, venv, ensurepip; tkinter.Tcl().eval('info patchlevel'); sys.exit(not (sys.implementation.name == 'cpython' and (3, 10) <= sys.version_info[:2] <= (3, 13) and sysconfig.get_platform() == 'win-amd64' and not sysconfig.get_config_var('Py_GIL_DISABLED')))"
"%~1" %2 -c "%ATS_PY_PROBE%" >nul 2>&1
if errorlevel 1 exit /b 1
set "ATS_PY_EXE=%~1"
set "ATS_PY_TAG=%~2"
exit /b 0
