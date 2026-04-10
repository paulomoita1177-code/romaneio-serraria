@echo off
echo ============================================
echo   ROMANEIO APP - PAXIUBA 2026
echo ============================================
echo Instalando dependencias...
py -m pip install flask openpyxl reportlab --quiet
echo Iniciando servidor...
echo.
echo  Acesse: http://localhost:5000
echo  Login: admin / Senha: admin123
echo.
echo Pressione CTRL+C para encerrar
echo ============================================
cd /d "%~dp0"
py app.py
pause
