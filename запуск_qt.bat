@echo off
chcp 65001 >nul
cd /d "%~dp0"

rem Tests may leave QT_QPA_PLATFORM=offscreen in the user environment.
if /I "%QT_QPA_PLATFORM%"=="offscreen" set "QT_QPA_PLATFORM="
if /I "%QT_QPA_PLATFORM%"=="minimal" set "QT_QPA_PLATFORM="
if /I "%QT_QPA_PLATFORM%"=="null" set "QT_QPA_PLATFORM="

py -3 -c "import PySide6" 1>nul 2>nul
if errorlevel 1 (
  echo [ERROR] PySide6 is not installed.
  echo Install: py -3 -m pip install -r ui_pyside6\requirements-qt.txt
  echo Or:      py -3 -m pip install PySide6
  pause
  exit /b 1
)

echo Starting ProtocolOOT Qt MVP...
set "PYTHONPATH=%CD%;%CD%\ProtocolOHT_next;%PYTHONPATH%"
py -3 "%~dp0main_qt.py" %*
set EXITCODE=%ERRORLEVEL%
if not "%EXITCODE%"=="0" (
  echo.
  echo [ERROR] Exit code %EXITCODE%. See traceback above.
  if exist "%~dp0qt_launch_error.log" (
    echo Log: %~dp0qt_launch_error.log
    type "%~dp0qt_launch_error.log"
  )
  pause
)
exit /b %EXITCODE%
