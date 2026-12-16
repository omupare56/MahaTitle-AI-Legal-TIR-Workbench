@echo off
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
if exist "C:\Program Files\Python314\python.exe" (
  "C:\Program Files\Python314\python.exe" -u RUN_WORKBENCH.py %*
) else (
  python -u RUN_WORKBENCH.py %*
)
if not "%~1"=="--check" pause
