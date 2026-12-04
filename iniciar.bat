@echo off
cd /d "C:\Users\salvi\Documents\anacom-ited"
rem Terminar servidores antigos que estejam a escutar na porta 8765
rem (o Windows permite varios processos na mesma porta e o antigo podia responder)
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":8765" ^| findstr "LISTENING"') do taskkill /f /pid %%a >nul 2>&1
start "ANACOM ITED" /min "C:\Users\salvi\anaconda3\python.exe" server.py
timeout /t 2 /nobreak >nul
start "" "http://127.0.0.1:8765"
