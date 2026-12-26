@echo off
title Office 2024 Installer

:: Verifica se esta rodando como Administrador; se nao, solicita elevacao (UAC)
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Solicitando permissao de Administrador...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

:: Executa o script PowerShell principal na mesma pasta
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Office 2024 Installer.ps1"
if %errorlevel% neq 0 (
    echo.
    echo O script foi encerrado com erro (codigo %errorlevel%).
    pause
)