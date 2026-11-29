@echo off
setlocal EnableExtensions DisableDelayedExpansion

set "PYTHONHOME="
set "PYTHONPATH="
set "pcf_runtime=%~dp0pcf-runtime"

if exist "%pcf_runtime%\." goto bundled

:find_python
where py.exe >nul 2>&1
if not errorlevel 1 goto python_launcher
where python.exe >nul 2>&1
if not errorlevel 1 goto python_command

echo Python 3.10 or later is required. Extract the entire portable ZIP or install Python and the PCF Parser dependencies.
set "pcf_exit=1"
goto finish

:bundled
if not exist "%pcf_runtime%\python.exe" goto bundled_incomplete
if not exist "%pcf_runtime%\python313.dll" goto bundled_incomplete
if not exist "%pcf_runtime%\python313.zip" goto bundled_incomplete
if not exist "%pcf_runtime%\python313._pth" goto bundled_incomplete
"%pcf_runtime%\python.exe" -E -B -c "import encodings" >nul
if errorlevel 1 goto bundled_failed
"%pcf_runtime%\python.exe" -E -B "%~dp0pcf-windows.py" %*
set "pcf_exit=%ERRORLEVEL%"
goto finish

:bundled_incomplete
echo Bundled Python files are missing from "%pcf_runtime%".
goto bundled_help

:bundled_failed
echo Bundled Python could not initialize.

:bundled_help
echo Extract the entire PCF Parser ZIP into a new folder. Checking for an installed Python.
goto find_python

:python_launcher
py.exe -3 -B "%~dp0pcf-windows.py" %*
set "pcf_exit=%ERRORLEVEL%"
goto finish

:python_command
python.exe -B "%~dp0pcf-windows.py" %*
set "pcf_exit=%ERRORLEVEL%"

:finish
if "%~1"=="" pause
exit /b %pcf_exit%
