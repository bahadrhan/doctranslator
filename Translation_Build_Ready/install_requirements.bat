@echo off
cd /d %~dp0
if exist ..\.venv_py313\Scripts\python.exe (
    ..\.venv_py313\Scripts\python.exe -m pip install -r Requirements.txt
) else (
    python -m pip install -r Requirements.txt
)
pause
