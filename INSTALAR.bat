@echo off
REM Instalacion en un computador nuevo (una sola vez).
cd /d "%~dp0"
echo === Instalando el bot de prorrogas ===
where python >nul 2>nul
if errorlevel 1 (
  echo.
  echo No encontre Python. Instalalo desde https://www.python.org/downloads/
  echo y marca la casilla "Add python.exe to PATH". Luego vuelve a correr este archivo.
  pause
  exit /b 1
)
echo.
echo Instalando librerias...
python -m pip install --upgrade pip -q
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo Fallo la instalacion de librerias. Revisa tu conexion a internet.
  pause
  exit /b 1
)
if not exist config.ini (
  copy config.ejemplo.ini config.ini >nul
  echo Se creo config.ini
)
echo.
echo Creando acceso directo en el Escritorio...
powershell -NoProfile -Command "$w=New-Object -ComObject WScript.Shell; $s=$w.CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Bot Prorrogas.lnk'); $s.TargetPath='%~dp0INICIAR_BOT.bat'; $s.WorkingDirectory='%~dp0'; $s.WindowStyle=7; $s.IconLocation='C:\Windows\System32\shell32.dll,165'; $s.Save()"
echo.
echo === Listo. Abre "Bot Prorrogas" en el Escritorio. ===
pause
