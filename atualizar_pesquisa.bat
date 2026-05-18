@echo off
title Atualizando Relatório de Importação — Pesquisa Supervisor
echo.
echo ============================================================
echo   Gerando IMPORTACAO_PESQUISA.xlsx...
echo ============================================================
echo.

call "c:\Projetos\.venv\Scripts\activate.bat"
python "c:\Projetos\PROJETO - PESQUISA SUPERVISOR\gerar_pesquisa.py"

echo.
if %ERRORLEVEL% EQU 0 (
    echo Relatório gerado com sucesso!
) else (
    echo ERRO ao gerar o relatório. Verifique as mensagens acima.
)
echo.
pause
