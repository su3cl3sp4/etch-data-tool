@echo off
setlocal
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
) else (
    python -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
)

if errorlevel 1 (
    echo.
    echo Startup failed. Install the project first by following V0.6_新功能與詳細操作手冊.txt.
    pause
)
