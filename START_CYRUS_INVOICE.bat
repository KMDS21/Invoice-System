@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  py -m venv .venv
  call .venv\Scripts\activate
  pip install -r requirements.txt
)
call .venv\Scripts\activate
if "%CITL_ADMIN_PASSWORD%"=="" set CITL_ADMIN_PASSWORD=ChangeMe123!
if "%CITL_SECRET_KEY%"=="" set CITL_SECRET_KEY=CHANGE-THIS-SECRET-KEY-BEFORE-USE
py app.py
pause
