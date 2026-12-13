@echo off
cd /d "%~dp0"
if exist "%~dp0dist\AutoXsheet_Portable\AutoXsheet_Portable.exe" (
    start "" "%~dp0dist\AutoXsheet_Portable\AutoXsheet_Portable.exe" %*
) else (
    pythonw main.py %* || python main.py %*
)
