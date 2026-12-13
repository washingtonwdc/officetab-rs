@echo off
setlocal
title Configuracoes Office Tab (Rust)
cd /d "%~dp0"

if exist "%~dp0officetab-config.exe" (
    start "" "%~dp0officetab-config.exe"
    if errorlevel 1 goto :erro_exec
    exit /b 0
)

if exist "%~dp0target\release\officetab-config.exe" (
    start "" "%~dp0target\release\officetab-config.exe"
    if errorlevel 1 goto :erro_exec
    exit /b 0
)

if exist "%~dp0target\debug\officetab-config.exe" (
    start "" "%~dp0target\debug\officetab-config.exe"
    if errorlevel 1 goto :erro_exec
    exit /b 0
)

echo [ERRO] officetab-config.exe nao encontrado.
pause
exit /b 1

:erro_exec
echo [ERRO] Falha ao iniciar officetab-config.exe.
pause
exit /b 1
