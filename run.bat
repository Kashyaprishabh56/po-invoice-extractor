@echo off
echo ==========================================
echo PO & Invoice Data Extraction Tool
echo ==========================================
echo.

REM Check if Python is available
where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Python not found in PATH.
    echo Trying common installation paths...
    
    set PYTHON_EXE=
    if exist "C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python312\python.exe" (
        set PYTHON_EXE=C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python312\python.exe
    ) else if exist "C:\Program Files\Python312\python.exe" (
        set PYTHON_EXE=C:\Program Files\Python312\python.exe
    ) else if exist "C:\Program Files\Python311\python.exe" (
        set PYTHON_EXE=C:\Program Files\Python311\python.exe
    ) else if exist "C:\Program Files\Python310\python.exe" (
        set PYTHON_EXE=C:\Program Files\Python310\python.exe
    )
    
    if "%PYTHON_EXE%"=="" (
        echo ERROR: Python not found. Please install Python 3.10+ from python.org
        pause
        exit /b 1
    )
    
    echo Found Python: %PYTHON_EXE%
) else (
    set PYTHON_EXE=python
)

echo.
echo Installing/updating dependencies...
%PYTHON_EXE% -m pip install -r backend/requirements.txt --quiet
if %errorlevel% neq 0 (
    echo ERROR: Failed to install dependencies
    pause
    exit /b 1
)

echo.
echo Starting server...
echo Backend: http://localhost:8000
echo Frontend: http://localhost:8000
echo API Docs: http://localhost:8000/docs
echo.
echo Press Ctrl+C to stop the server
echo.

%PYTHON_EXE% start_backend.py

pause