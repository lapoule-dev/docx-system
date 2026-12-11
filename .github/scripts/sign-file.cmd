@echo off
rem Inno Setup SignTool hook: Inno calls this with the quoted file name ($f).
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0sign-windows.ps1" %1
exit /b %ERRORLEVEL%
