@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    where py >nul 2>&1
    if errorlevel 1 (
        python -m venv .venv
    ) else (
        py -3 -m venv .venv
    )
)
if not exist ".venv\Scripts\python.exe" goto gagal
if not exist ".venv\ready" (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto gagal
    echo OK > ".venv\ready"
)
".venv\Scripts\python.exe" -m streamlit run app.py
if errorlevel 1 goto gagal
exit /b 0
:gagal
echo Periksa instalasi Python 3.11 atau 3.12 dan koneksi internet.
pause
