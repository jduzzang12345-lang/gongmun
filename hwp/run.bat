@echo off
cd /d "%~dp0"
set PY=
where py >nul 2>nul && set PY=py
if not defined PY ( where python >nul 2>nul && set PY=python )
if not defined PY (
  echo [오류] 파이썬이 없습니다. python.org 에서 "Add python.exe to PATH" 체크 후 설치하세요.
  pause & exit /b 1
)
%PY% -m pip install --quiet pywin32
%PY% app.py
if errorlevel 1 pause
