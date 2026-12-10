@echo off
rem Instalador do Outlook Web MCP (Windows 11, sem administrador). Veja installer\LEIA-ME.txt
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0installer\install.ps1" %*
pause
