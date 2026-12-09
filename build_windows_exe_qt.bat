@echo off
setlocal EnableExtensions
cd /d "%~dp0"

rem Qt onedir build. Prefer Python 3.12.
rem Avoid Cyrillic in echo lines: cmd may mis-parse UTF-8 without BOM.

set "DEPLOY_ROOT=D:\ProtocolOOT_builds\Windows"

echo Building ProtocolOOT_qt [PySide6 onedir]
echo Install: py -3.12 -m pip install -r requirements.txt -r requirements-build.txt PySide6
echo.

set "BUILD_ARGS=%*"
if not "%~1"=="" goto run_build

set "APP_VERSION="
for /f "delims=" %%V in ('py -3.12 "%~dp0build_windows_exe_qt.py" --print-version 2^>nul') do set "APP_VERSION=%%V"
if not defined APP_VERSION for /f "delims=" %%V in ('py -3 "%~dp0build_windows_exe_qt.py" --print-version 2^>nul') do set "APP_VERSION=%%V"
if not defined APP_VERSION (
  echo ERROR: cannot read APP_VERSION
  pause
  exit /b 1
)

set "BUILD_OUT=%DEPLOY_ROOT%\%APP_VERSION%-qt"
echo Output folder: %BUILD_OUT%
set "BUILD_ARGS=%BUILD_OUT%"

:run_build
py -3.12 "%~dp0build_windows_exe_qt.py" %BUILD_ARGS%
if errorlevel 1 goto try_py3
goto done_ok

:try_py3
echo.
echo Retry with py -3 ...
py -3 "%~dp0build_windows_exe_qt.py" %BUILD_ARGS%
if errorlevel 1 goto fail
goto done_ok

:fail
echo.
echo BUILD FAILED
pause
exit /b 1

:done_ok
echo.
echo DONE
pause
exit /b 0
