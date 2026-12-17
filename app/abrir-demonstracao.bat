@echo off
title Central de Laudos (demonstracao)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0servidor.ps1" -Raiz "%~dp0..\demonstracao" -Porta 8766
