@echo off
REM Run the background worker in this console (for troubleshooting). Ctrl+C or uninstall_worker.ps1 -StopOnly to stop.
REM Normally the worker runs from Task Scheduler - see scripts\install_worker.ps1.
"%~dp0..\venv\Scripts\python.exe" "%~dp0..\src\worker.py"
