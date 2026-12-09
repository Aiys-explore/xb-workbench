@echo off
setlocal
cd /d "%~dp0"
if not exist "runtime\python.exe" (
    echo Please extract the entire AFS workbench package.
    pause
    exit /b 1
)
"runtime\python.exe" -B "app\workbench.py" --port 8785 %*
if errorlevel 1 pause
