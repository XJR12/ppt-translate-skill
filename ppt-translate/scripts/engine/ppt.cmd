@echo off
setlocal
set "PYTHONUTF8=1"
if defined PPT_PYTHON goto run
set "PPT_PYTHON=python"
if defined VIRTUAL_ENV goto run
if exist "%~dp0.venv\Scripts\python.exe" (
    set "PPT_PYTHON=%~dp0.venv\Scripts\python.exe"
    goto run
)
if exist "%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" set "PPT_PYTHON=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
:run
if /I "%~1"=="selftest" goto test
"%PPT_PYTHON%" -X utf8 "%~dp0ppt.py" %*
exit /b %ERRORLEVEL%
:test
"%PPT_PYTHON%" -X utf8 "%~dp0selftest.py"
exit /b %ERRORLEVEL%
