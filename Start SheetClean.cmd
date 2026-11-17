@echo off
setlocal
pushd "%~dp0" || exit /b 1
title SheetClean
if not exist ".venv\Scripts\python.exe" (
    echo SheetClean needs one-time setup. Follow the Windows Setup section in README.md.
    pause
    popd
    exit /b 1
)
".venv\Scripts\python.exe" -c "import streamlit, pandas, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo SheetClean dependencies are missing or could not be loaded.
    echo Follow the Windows Setup section in README.md, then launch again.
    pause
    popd
    exit /b 1
)
if not defined STREAMLIT_SERVER_PORT set "STREAMLIT_SERVER_PORT=8501"
echo Open http://127.0.0.1:%STREAMLIT_SERVER_PORT% if the browser does not open.
echo Leave this window open while using SheetClean. Press Ctrl+C to stop it.
".venv\Scripts\python.exe" -m streamlit run app.py --server.address=127.0.0.1 --browser.gatherUsageStats=false
set "exit_code=%errorlevel%"
if not "%exit_code%"=="0" (
    echo SheetClean stopped with an error. See the message above or README.md.
    pause
)
popd
exit /b %exit_code%
