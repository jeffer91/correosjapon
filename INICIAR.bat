@echo off
cd /d "%~dp0"
if exist .venv\Scripts\python.exe goto deps
python -m venv .venv
if not exist .venv\Scripts\python.exe py -3 -m venv .venv
if not exist .venv\Scripts\python.exe goto error
:deps
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto error
.venv\Scripts\python.exe app.py
if errorlevel 1 goto error
exit /b 0
:error
echo Revise Python, dependencias y Microsoft Edge.
pause
exit /b 1
