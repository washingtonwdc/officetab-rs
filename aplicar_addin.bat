@echo off
title OfficeTab Rs - Aplicar correcao
echo.
echo ============================================================
echo   OfficeTab Rs v0.2.5 - Reativar o add-in do Office
echo ============================================================
echo.
echo O antivirus ou uma limpeza apagou a DLL registrada do add-in.
echo Este script copia a DLL correta (target\release) para a pasta
echo registrada e registra o add-in novamente.
echo.

if not exist "C:\Users\washi\officetab-rs\target\release\officetab_rs.dll" (
    echo [ERRO] DLL release nao encontrada em:
    echo        C:\Users\washi\officetab-rs\target\release\officetab_rs.dll
    echo.
    pause
    exit /b 1
)

rem ---- Auto-elevacao para administrador (necessario para registro COM) ----
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Solicitando permissao de administrador ^(UAC^)...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

echo [1/2] Copiando DLL para a pasta registrada (target\debug)...
copy /Y "C:\Users\washi\officetab-rs\target\release\officetab_rs.dll" "C:\Users\washi\officetab-rs\target\debug\officetab_rs.dll" >nul
if errorlevel 1 (
    echo [ERRO] Falha ao copiar a DLL.
    echo.
    pause
    exit /b 1
)
echo       OK - DLL copiada.

echo.
echo [2/2] Registrando o add-in (confirme a janela de sucesso do Windows)...
regsvr32 "C:\Users\washi\officetab-rs\target\debug\officetab_rs.dll"

echo.
echo ============================================================
echo   CONCLUIDO!
echo.
echo   1. Feche TODAS as janelas do Word e Excel.
echo   2. Abra o Word novamente - as abas voltam a funcionar
echo      e NAO aparecem na tela de abertura.
echo.
echo   Se o problema voltar, o ANTIVIRUS esta apagando a DLL.
echo   Adicione EXCECAO para a pasta:
echo      C:\Users\washi\officetab-rs
echo   (Seguranca do Windows ^> Protecao contra virus ^>
echo    Gerenciar configuracoes ^> Exclusoes)
echo ============================================================
echo.
pause
