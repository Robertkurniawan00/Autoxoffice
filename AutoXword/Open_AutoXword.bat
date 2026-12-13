@echo off
cd /d "%~dp0"
if exist "%~dp0dist\AutoXword_Portable\AutoXword_Portable.exe" (
    start "" "%~dp0dist\AutoXword_Portable\AutoXword_Portable.exe" %*
) else (
    pythonw main.py %* || python main.py %*
)
