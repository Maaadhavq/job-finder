@echo off
title Job Finder
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
%PY% --version >nul 2>nul
if errorlevel 1 (
  echo Python was not found. Install it from https://www.python.org/downloads/
  echo and tick "Add python.exe to PATH" during setup, then run this again.
  pause
  exit /b 1
)
echo First start downloads about 90 MB; progress is shown below...
%PY% -m pip install --prefer-binary --disable-pip-version-check -r requirements.txt
echo.
echo Job Finder is starting. Your browser will open at http://localhost:8501
echo Keep this window open while you use the app. Close it to stop the app.
start "" cmd /c "timeout /t 6 /nobreak >nul & start http://localhost:8501"
%PY% -m streamlit run app.py
pause
