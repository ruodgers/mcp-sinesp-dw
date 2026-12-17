@echo off
title SINESP DW - Painel Web v1.2
cd /d "%~dp0"

echo ========================================================
echo   SINESP DW - Painel de Extracao Automatica
echo   Modo Portatil (Sem necessidade de Administrador)
echo ========================================================
echo.
echo Localizando ambiente Python...

set "PYTHONNOUSERSITE=1"
set PYTHON_CMD=

if exist "%~dp0python_runtime\python.exe" (
    set "PYTHON_CMD=%~dp0python_runtime\python.exe"
) else if exist "%~dp0.venv\Scripts\python.exe" (
    set "PYTHON_CMD=%~dp0.venv\Scripts\python.exe"
) else (
    where python >nul 2>&1
    if %errorlevel% equ 0 (
        set "PYTHON_CMD=python"
    )
)

if "%PYTHON_CMD%"=="" (
    echo [ERRO] Python nao encontrado na pasta python_runtime nem no sistema.
    echo Por favor, certifique-se de que a pasta foi descompactada completamente.
    echo.
    pause
    exit /b 1
)

echo Iniciando o servidor em http://localhost:8000 ...
echo Seu navegador padrao abrira automaticamente.
echo (Para encerrar o painel no final do dia, basta fechar esta janela)
echo.

"%PYTHON_CMD%" app_web.py

if %errorlevel% neq 0 (
    echo.
    echo O servidor foi encerrado.
    pause
)
