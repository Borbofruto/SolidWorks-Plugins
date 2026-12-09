@echo off
title Instalar Add-in GVL Planilha Sync (SOLIDWORKS 2025)

:: Solicita elevacao de Administrador automaticamente (necessario para registrar COM no HKLM)
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Solicitando permissao de Administrador para compilar/registrar o Add-in...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

set "DLL_PATH=%~dp0bin\SwGvlSheetSync.dll"
set "BUILD_SCRIPT=%~dp0scripts\build.ps1"
set "REGASM=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"

:: Se a DLL ainda nao foi compilada (ex: logo apos clonar do GitHub), compila automaticamente
if not exist "%DLL_PATH%" (
    echo DLL ainda nao compilada. Executando build automatico...
    echo.
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%BUILD_SCRIPT%"
    if %errorlevel% neq 0 (
        echo.
        echo [ERRO] Falha ao compilar o Add-in.
        pause
        exit /b 1
    )
    echo.
)

echo Registrando Add-in COM 64-bit para o SOLIDWORKS...
"%REGASM%" /codebase "%DLL_PATH%"
if %errorlevel% neq 0 (
    echo.
    echo [ERRO] Falha no registro COM.
    pause
    exit /b 1
)

echo.
echo ====================================================================
echo  Add-in "GVL Planilha Sync" instalado com sucesso!
echo  Reinicie o SOLIDWORKS para ver:
echo    - Aba "GVL Planilha" no CommandManager (Peca e Montagem)
echo    - Painel lateral "GVL Planilha" no Task Pane (lado direito)
echo ====================================================================
echo.
pause
