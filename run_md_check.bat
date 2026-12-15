@echo off
setlocal EnableExtensions
title MD Check - keep this window open while using the tool (close it to exit)
cd /d "%~dp0"

rem ---- Find a Python that has pandas + openpyxl + flask --------------------------
rem Optional: put the full path of python.exe in python_path.txt to force a specific Python.
set "PY="
set "FIRSTPY="
set "CAND="
if exist "python_path.txt" set /p CAND=<"python_path.txt"
if defined CAND call :try "%CAND%"
call :try "%USERPROFILE%\miniforge3\python.exe"
call :try "C:\ProgramData\miniforge3\python.exe"
call :try "%LOCALAPPDATA%\miniforge3\python.exe"
call :try "%USERPROFILE%\anaconda3\python.exe"
call :try "C:\ProgramData\anaconda3\python.exe"
call :try "%LOCALAPPDATA%\anaconda3\python.exe"
call :try "%USERPROFILE%\miniconda3\python.exe"
for /f "delims=" %%P in ('where python 2^>nul') do call :try "%%P"
for /f "delims=" %%P in ('where py 2^>nul') do call :try "%%P"
if defined PY goto run

if not defined FIRSTPY (
  echo.
  echo [MD Check] Python was not found on this computer.
  echo Please install Python ^(e.g. Miniforge / Anaconda / python.org^), then run this file again.
  echo See docs\USER_GUIDE.md, section "First-time setup".
  echo.
  pause
  exit /b 1
)
echo.
echo [MD Check] Found Python: %FIRSTPY%
echo but the required packages are missing: pandas, openpyxl, flask
choice /c YN /m "Install them now (needs internet)"
if errorlevel 2 exit /b 1
"%FIRSTPY%" -m pip install --user pandas openpyxl flask
"%FIRSTPY%" -c "import pandas, openpyxl, flask" >nul 2>&1
if errorlevel 1 (
  echo Installation failed. Please ask IT / a colleague to install pandas, openpyxl and flask.
  pause
  exit /b 1
)
set "PY=%FIRSTPY%"

:run
echo [MD Check] Using Python: %PY%
"%PY%" "%~dp0scripts\md_check_web.py"
if errorlevel 1 pause
exit /b 0

:try
if defined PY exit /b 0
if "%~1"=="" exit /b 0
if not exist "%~1" exit /b 0
"%~1" -c "import pandas, openpyxl, flask" >nul 2>&1 && set "PY=%~1"
if not defined FIRSTPY "%~1" -c "import sys" >nul 2>&1 && set "FIRSTPY=%~1"
exit /b 0
