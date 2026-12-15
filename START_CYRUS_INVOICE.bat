@echo off
setlocal
cd /d "%~dp0"

REM --- PostgreSQL must be listening before the app starts --------------------
set "PGPORT=5432"
if not "%CITL_DB_PORT%"=="" set "PGPORT=%CITL_DB_PORT%"
netstat -an | find ":%PGPORT%" | find "LISTENING" >nul 2>&1
if errorlevel 1 (
  echo.
  echo ERROR: PostgreSQL is not running on this computer ^(port %PGPORT%^).
  echo Start the PostgreSQL service, then run this file again:
  echo     net start postgresql-x64-18
  echo.
  pause
  exit /b 1
)

if not exist .venv\Scripts\python.exe (
  py -m venv .venv
)

.venv\Scripts\python.exe -c "import psycopg" >nul 2>&1
if errorlevel 1 (
  echo Installing Python dependencies...
  .venv\Scripts\python.exe -m pip install -r requirements.txt
)

REM Connection settings (stored once with setx CITL_DB_*)
if "%CITL_DB_HOST%"=="" set CITL_DB_HOST=127.0.0.1
if "%CITL_DB_PORT%"=="" set CITL_DB_PORT=5432
if "%CITL_DB_USER%"=="" set CITL_DB_USER=postgres
if "%CITL_DB_NAME%"=="" set CITL_DB_NAME=cyrus_invoice

if "%CITL_ADMIN_PASSWORD%"=="" set CITL_ADMIN_PASSWORD=ChangeMe123!
if "%CITL_SECRET_KEY%"=="" set CITL_SECRET_KEY=CHANGE-THIS-SECRET-KEY-BEFORE-USE

echo Starting Cyrus Invoice System on http://127.0.0.1:5000 ...
.venv\Scripts\python.exe app.py
pause
