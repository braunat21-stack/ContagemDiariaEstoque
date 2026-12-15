@echo off
title Dashboard de Contagem Diaria
cd /d "%~dp0"
echo Iniciando Dashboard de Contagem Diaria...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Atualizar_Dashboard.ps1"
