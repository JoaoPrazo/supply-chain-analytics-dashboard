@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Atualizacao - Supply Chain Analytics V2

echo ==================================================
echo    ATUALIZAR SUPPLY CHAIN ANALYTICS  -  V2
echo ==================================================
echo.

if not exist "gerar_supply_chain_v2.py" goto :semgerador

rem --- planilha: arquivo arrastado sobre o BAT, ou a Cadastros*.xlsx mais recente da pasta
set "PLANILHA=%~1"
if defined PLANILHA goto :templanilha
for /f "delims=" %%F in ('dir /b /a-d /o-d "Cadastros*.xlsx" 2^>nul') do if not defined PLANILHA set "PLANILHA=%%F"
if not defined PLANILHA goto :semplanilha
:templanilha

echo Planilha selecionada: %PLANILHA%
echo Abas lidas automaticamente, incluindo AJUSTES (ajustes de inventario) quando presente.
echo Gerando Supply_Chain_Analytics_V2.html ...
echo (a versao anterior so e substituida se TODA a geracao terminar sem erro)
echo.

rem --- Python 3.8+: launcher "py" ou "python"
set "PYEXE="
where py >nul 2>nul
if not errorlevel 1 set "PYEXE=py -3"
if defined PYEXE goto :rodar
where python >nul 2>nul
if errorlevel 1 goto :sempython
set "PYEXE=python"

:rodar
%PYEXE% "gerar_supply_chain_v2.py" "%PLANILHA%" "Supply_Chain_Analytics_V2.html"
if errorlevel 1 goto :falha
if not exist "Supply_Chain_Analytics_V2.html" goto :falha

echo.
echo SUCESSO: painel atualizado - Supply_Chain_Analytics_V2.html
echo Versoes anteriores (ultimas 5) ficam na pasta "anteriores".
start "" "Supply_Chain_Analytics_V2.html"
echo.
pause
exit /b 0

:semgerador
echo ERRO: gerar_supply_chain_v2.py nao encontrado nesta pasta.
goto :falha
:semplanilha
echo ERRO: nenhuma planilha Cadastros*.xlsx encontrada nesta pasta.
echo Salve a planilha atualizada aqui (ou arraste-a sobre este arquivo).
goto :falha
:sempython
echo ERRO: Python 3.8 ou superior nao encontrado. Instale em python.org (marque "Add to PATH").
goto :falha

:falha
echo.
echo FALHA: o painel NAO foi atualizado. A versao anterior foi preservada.
echo Veja as mensagens acima e o arquivo atualizacao.log.
echo Se a planilha estiver aberta no Excel, salve, feche e tente de novo.
echo.
pause
exit /b 1
