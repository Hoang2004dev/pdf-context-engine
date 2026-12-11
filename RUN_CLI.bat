@echo off
setlocal DisableDelayedExpansion
cd /d "%~dp0"
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "VENV_PY=.venv\Scripts\python.exe"
set "STAGE=Checking existing virtual environment"
if not exist "%VENV_PY%" goto :find_python
"%VENV_PY%" -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto :install
echo Existing virtual environment is not usable. Trying to repair it.
:find_python
set "STAGE=Finding Python 3.10+"
python -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto :use_python
python3 -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto :use_python3
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto :use_launcher
echo No usable Python 3.10+ found on PATH.
echo Try: python --version
where python 2>nul
where py 2>nul
goto :fail
:use_python
set "STAGE=Creating virtual environment with python"
echo Using python...
python -m venv .venv
if errorlevel 1 goto :fail
goto :install
:use_python3
set "STAGE=Creating virtual environment with python3"
echo Using python3...
python3 -m venv .venv
if errorlevel 1 goto :fail
goto :install
:use_launcher
set "STAGE=Creating virtual environment with py -3"
echo Using py -3...
py -3 -m venv .venv
if errorlevel 1 goto :fail
:install
set "STAGE=Checking Python environment"
"%VENV_PY%" --version
if errorlevel 1 goto :fail
set "STAGE=Installing Python dependencies"
"%VENV_PY%" -c "import pymupdf, PIL, openpyxl" >nul 2>&1
if not errorlevel 1 goto :run_cli
"%VENV_PY%" -m pip install -r requirements.txt
if errorlevel 1 goto :fail
:run_cli
if /i "%~1"=="run" goto :explicit_command
if /i "%~1"=="doctor" goto :explicit_command
if /i "%~1"=="models" goto :explicit_command
if /i "%~1"=="excel" goto :explicit_command
if /i "%~1"=="login" goto :explicit_command
"%VENV_PY%" -X utf8 -u cli_engine.py run %*
set "RC=%ERRORLEVEL%"
goto :finish
:explicit_command
"%VENV_PY%" -X utf8 -u cli_engine.py %*
set "RC=%ERRORLEVEL%"
:finish
echo.
echo Exit code: %RC% - see state\run_log.txt and state\errors.txt if present.
exit /b %RC%
:fail
echo.
echo Failed step: %STAGE%
echo Read the error above. Model CLI settings are separate from Python setup.
echo If the virtual environment is broken, rename .venv and retry.
exit /b 1
