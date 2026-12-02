# PO & Invoice Data Extraction Tool - PowerShell Launcher
# Run with: PowerShell -ExecutionPolicy Bypass -File run.ps1

Write-Host "==========================================" -ForegroundColor Cyan
Write-Host "PO & Invoice Data Extraction Tool" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Cyan
Write-Host ""

# Find Python
$pythonPaths = @(
    "C:\Users\$env:USERNAME\AppData\Local\Programs\Python\Python312\python.exe",
    "C:\Program Files\Python312\python.exe",
    "C:\Program Files\Python311\python.exe",
    "C:\Program Files\Python310\python.exe",
    "python.exe"
)

$pythonExe = $null
foreach ($path in $pythonPaths) {
    if (Test-Path $path -ErrorAction SilentlyContinue) {
        $pythonExe = $path
        break
    }
    # Check if in PATH
    $found = Get-Command $path -ErrorAction SilentlyContinue
    if ($found) {
        $pythonExe = $path
        break
    }
}

if (-not $pythonExe) {
    Write-Error "Python not found. Please install Python 3.10+ from python.org"
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "Found Python: $pythonExe" -ForegroundColor Green
Write-Host ""

Write-Host "Installing/updating dependencies..." -ForegroundColor Yellow
& $pythonExe -m pip install -r backend/requirements.txt
if ($LASTEXITCODE -ne 0) {
    Write-Error "Failed to install dependencies"
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host ""
Write-Host "Starting server..." -ForegroundColor Green
Write-Host "Backend:  http://localhost:8000" -ForegroundColor Cyan
Write-Host "Frontend: http://localhost:8000" -ForegroundColor Cyan
Write-Host "API Docs: http://localhost:8000/docs" -ForegroundColor Cyan
Write-Host ""
Write-Host "Press Ctrl+C to stop the server" -ForegroundColor Yellow
Write-Host ""

& $pythonExe start_backend.py