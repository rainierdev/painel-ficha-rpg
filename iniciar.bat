@echo off
cd /d "%~dp0"
echo Computador: http://localhost:8000
echo Celular (mesmo Wi-Fi): http://SEU-IP:8000  (o IPv4 aparece abaixo)
ipconfig | findstr /i "IPv4"
echo Para encerrar, feche esta janela.
start "" http://localhost:8000
where py >nul 2>nul
if %errorlevel%==0 (py -m http.server 8000) else (python -m http.server 8000)
pause
