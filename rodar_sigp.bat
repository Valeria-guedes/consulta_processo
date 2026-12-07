@echo off
cd /d "C:\Users\genaysa.almeida\Downloads\consulta_processo-main\consulta_processo-main"

set GDRIVE_FILE_ID=19wM7szJduI3f4BjSarYCyswhsbe3UwJ5
set GDRIVE_CREDENTIALS_PATH=C:\Users\genaysa.almeida\Downloads\consulta_processo-main\consulta_processo-main\service_account.json
set SMTP_HOST=smtp.gmail.com
set SMTP_PORT=587
set SMTP_USER=faturamentosrac@gmail.com
set EMAIL_DESTINO=faturamentosrac@gmail.com,faturamentoaparecidasms@gmail.com
set SMTP_PASSWORD=houliveetnfblmsk

python.exe automacao_sigp.py >> logs\execucao_agendada.log 2>&1

