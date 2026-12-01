@echo off
cd /d "C:\Users\valeria.guedes\Desktop\auto-protocolo"

if not exist "logs" mkdir "logs"
set "LOG_FILE=logs\automacao_%date:~6,4%%date:~3,2%%date:~0,2%.log"

set "UV_EXE=%USERPROFILE%\.local\bin\uv.exe"
if not exist "%UV_EXE%" set "UV_EXE=uv"

echo ======================================== >> "%LOG_FILE%"
echo Inicio: %date% %time% >> "%LOG_FILE%"
"%UV_EXE%" run python -u automacao_sigp.py >> "%LOG_FILE%" 2>&1
echo Fim (codigo %errorlevel%): %date% %time% >> "%LOG_FILE%"
