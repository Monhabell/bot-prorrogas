@echo off
cd /d "%~dp0"
where pythonw >nul 2>nul && (start "" pythonw "%~dp0interfaz.py") || (python "%~dp0interfaz.py")
