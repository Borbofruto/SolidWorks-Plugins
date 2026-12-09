@echo off
title Desinstalar Add-in GVL Planilha Sync (SOLIDWORKS)

net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Solicitando permissao de Administrador para remover o Add-in...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

set "DLL_PATH=%~dp0bin\SwGvlSheetSync.dll"
set "REGASM=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"

if not exist "%DLL_PATH%" (
    echo [AVISO] DLL nao encontrada em: %DLL_PATH%
    echo Tentando limpar chaves de registro diretamente...
    reg delete "HKLM\SOFTWARE\SolidWorks\Addins\{7F3D9B2A-4C61-4E8B-9A15-2D8F6E01C450}" /f >nul 2>&1
    reg delete "HKCU\Software\SolidWorks\AddInsStartup\{7F3D9B2A-4C61-4E8B-9A15-2D8F6E01C450}" /f >nul 2>&1
    echo Limpeza concluida.
    pause
    exit /b 0
)

echo Removendo registro COM do Add-in...
"%REGASM%" /u "%DLL_PATH%"
echo.
echo Add-in removido do SOLIDWORKS.
pause
