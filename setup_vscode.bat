@echo off
echo ==========================================
echo VS Code Setup for PO Invoice Extractor
echo ==========================================
echo.

REM Check Python installation
set PYTHON_PATH=C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python312\python.exe

if not exist "%PYTHON_PATH%" (
    echo Python not found at expected location.
    echo Please install Python 3.12 from python.org
    echo Or update PYTHON_PATH in this script.
    pause
    exit /b 1
)

echo Found Python: %PYTHON_PATH%
echo.

REM Install dependencies
echo Installing dependencies...
"%PYTHON_PATH%" -m pip install --upgrade pip
"%PYTHON_PATH%" -m pip install -r backend/requirements.txt

if %errorlevel% neq 0 (
    echo Failed to install dependencies
    pause
    exit /b 1
)

echo.
echo ==========================================
echo Setup Complete!
echo ==========================================
echo.
echo Next steps in VS Code:
echo 1. Open this folder in VS Code (File > Open Folder)
echo 2. Press Ctrl+Shift+P > "Python: Select Interpreter"
echo 3. Choose: %PYTHON_PATH%
echo 4. Press F5 to start debugging (or Ctrl+Shift+P > Tasks: Run Task > Start Web Server)
echo 5. Open browser to http://localhost:8000
echo.
echo Or simply double-click run.bat to start without VS Code
echo.
pause