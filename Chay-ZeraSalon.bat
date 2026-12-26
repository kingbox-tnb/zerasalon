@echo off
title ZeraSalon Server (Port 4173)
echo ============================================
echo   ZeraSalon - Phan Mem Quan Ly Salon & Spa
echo ============================================
echo Dang khoi chay may chu tai http://localhost:4173 ...
start "" "http://localhost:4173/"
python -m http.server 4173 --directory "%~dp0"
pause
