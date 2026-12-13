@echo off
cd /d "%~dp0"
if exist "%~dp0dist\AutoXslide_Portable\AutoXslide_Portable.exe" (
    start "" "%~dp0dist\AutoXslide_Portable\AutoXslide_Portable.exe" %*
) else (
    pythonw main.py %* || python main.py %*
)
