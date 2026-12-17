@echo off
rem Build ExcelFastFix with the .NET Framework csc compiler.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1"
pause
