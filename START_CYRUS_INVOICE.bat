@echo off
setlocal
cd /d "%~dp0"

REM --- MySQL must be listening before the app starts -------------------------
netstat -an | find ":3306" | find "LISTENING" >nul 2>&1
if errorlevel 1 (
  echo.
  echo ERROR: MySQL is not running on this computer.
  echo Start the MySQL service, then run this file again:
  echo     net start MySQL84
  echo.
  pause
  exit /b 1
)

if not exist .venv\Scripts\python.exe (
  py -m venv .venv
  .venv\Scripts\python.exe -m pip install -r requirements.txt
)

REM Connection settings (stored once with setx CITL_DB_*)
if "%CITL_DB_HOST%"=="" set CITL_DB_HOST=127.0.0.1
if "%CITL_DB_PORT%"=="" set CITL_DB_PORT=3306
if "%CITL_DB_USER%"=="" set CITL_DB_USER=root
if "%CITL_DB_NAME%"=="" set CITL_DB_NAME=cyrus_invoice

if "%CITL_ADMIN_PASSWORD%"=="" set CITL_ADMIN_PASSWORD=ChangeMe123!
if "%CITL_SECRET_KEY%"=="" set CITL_SECRET_KEY=CHANGE-THIS-SECRET-KEY-BEFORE-USE

echo Starting Cyrus Invoice System on http://127.0.0.1:5000 ...
.venv\Scripts\python.exe app.py
pause
