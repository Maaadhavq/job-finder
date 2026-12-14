@echo off
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
%PY% -m pip install --prefer-binary --disable-pip-version-check -r requirements.txt
%PY% jobfinder.py
pause
