@echo off
REM Abre un Chrome aparte que el bot puede usar (con su propio perfil).
REM Inicia sesion ahi en Talento Humano; la sesion queda guardada en ese perfil.
set "CHROME=C:\Program Files\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" (
  echo No encontre Google Chrome instalado.
  pause
  exit /b 1
)
REM Perfil: el de siempre si existe; si no, uno dentro de la carpeta del bot.
set "PERFIL=D:\Perfil\ChromeBot"
if not exist "%PERFIL%" set "PERFIL=%~dp0perfil_chrome_bot"
start "" "%CHROME%" --remote-debugging-port=9222 --user-data-dir="%PERFIL%" "https://gesiapps.saludcapital.gov.co/contratos/contratos"
