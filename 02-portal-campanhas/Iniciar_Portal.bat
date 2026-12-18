@echo off
chcp 65001 >nul
title Portal de Campanhas - Trade (Servidor)
cd /d "%~dp0"

echo ========================================================
echo   INICIANDO PORTAL DE CAMPANHAS NA REDE INTERNA
echo ========================================================
echo.
echo   Enderecos ativos da sua maquina (use a porta :8501):
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| findstr /i "IPv4"') do (
    for /f "tokens=* delims= " %%b in ("%%a") do echo     - %%b:8501
)
echo.
echo   [!] Mantenha esta janela aberta enquanto o site estiver no ar.
echo   [!] Para encerrar o servidor, feche esta janela ou aperte Ctrl+C.
echo ========================================================
echo.

py -m streamlit run app_campanhas.py --server.address 0.0.0.0 --server.port 8501
pause