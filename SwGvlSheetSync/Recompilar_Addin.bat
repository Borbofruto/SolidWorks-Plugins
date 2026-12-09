@echo off
title Recompilar Add-in GVL Planilha Sync
echo Feche o SOLIDWORKS antes de recompilar para liberar a DLL.
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\build.ps1"
echo.
pause
