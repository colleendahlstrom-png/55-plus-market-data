@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_daily_inventory.ps1" -InventoryDate "%~1"
pause
