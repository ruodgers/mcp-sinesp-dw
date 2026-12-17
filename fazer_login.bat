@echo off
title Autenticacao SINESP DW - Gov.br
cd /d "%~dp0"
echo ============================================================
echo        SINESP DW - Autenticacao Gov.br / SINESP
echo        Modo Seguro e Portatil (Sem Administrador)
echo ============================================================
echo.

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
    echo Certifique-se de que a pasta foi descompactada completamente.
    echo.
    pause
    exit /b 1
)

echo Abrindo o navegador para autenticacao...
echo Faca o login normalmente com CPF, senha e 2FA do Gov.br.
echo.
echo O sistema detectara a conclusao e salvara a sessao automaticamente.
echo.

"%PYTHON_CMD%" sinesp_mcp_server.py login

if %errorlevel% equ 0 (
    echo.
    echo ============================================================
    echo   [OK] Sessao autenticada e salva com sucesso!
    echo ============================================================
) else (
    echo.
    echo ============================================================
    echo   [AVISO] O processo de login foi encerrado ou falhou.
    echo ============================================================
)

echo.
echo Esta janela pode ser fechada.
timeout /t 5
