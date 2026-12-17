@echo off
title Preparar Pacote Portatil do Setor - SINESP DW
cd /d "%~dp0"

echo ========================================================
echo   Gerador do Pacote Portatil para o Setor (SINESP DW)
echo ========================================================
echo.

set PYTHON_CMD=
if exist "%~dp0.venv\Scripts\python.exe" (
    set "PYTHON_CMD=%~dp0.venv\Scripts\python.exe"
) else (
    where python >nul 2>&1
    if %errorlevel% equ 0 (
        set "PYTHON_CMD=python"
    )
)

if "%PYTHON_CMD%"=="" (
    echo [ERRO] Python nao encontrado.
    pause
    exit /b 1
)

"%PYTHON_CMD%" scripts\gerar_pacote_portatil.py

echo.
pause
