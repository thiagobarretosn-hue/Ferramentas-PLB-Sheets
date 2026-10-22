@echo off
REM Deploy GAS deste repositorio pelo script central (C:\DEV\Sheets\_deploy).
powershell.exe -NoProfile -NoExit -ExecutionPolicy Bypass -File "C:\DEV\Sheets\_deploy\gas-deploy.ps1" -Repo "%~dp0."
