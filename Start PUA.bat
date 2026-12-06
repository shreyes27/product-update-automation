@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
  echo Python virtual environment not found at .venv.
  echo Follow the Initial setup section in README.md, then run this launcher again.
  pause
  exit /b 1
)

".venv\Scripts\python.exe" -c "import fastapi, uvicorn, multipart" >nul 2>nul
if errorlevel 1 (
  echo Web dependencies are missing from .venv.
  echo Run: .venv\Scripts\python.exe -m pip install -r requirements.txt
  pause
  exit /b 1
)

echo Starting the local Product Update Automation interface...
echo Keep this window open. Press Ctrl+C here to stop it safely.
".venv\Scripts\python.exe" src\launch.py
set "APP_EXIT=%ERRORLEVEL%"
if not "%APP_EXIT%"=="0" (
  echo The local application stopped with exit code %APP_EXIT%.
  pause
)
endlocal & exit /b %APP_EXIT%
