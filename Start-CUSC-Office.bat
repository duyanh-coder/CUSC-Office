@echo off
title CUSC OFFICE 2024 - Windows Local Launcher
cd /d "%~dp0"

echo [CUSC OFFICE] Starting lightweight local bridge (port 4178)...
start "CUSC-OFFICE-Bridge" /min node --max-old-space-size=256 "%~dp0cusc-bridge\server.js"

timeout /t 2 /nobreak >nul

echo [CUSC OFFICE] Launching Windows App window...
if exist "%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe" (
    start "" "%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe" --app=http://127.0.0.1:4178 --window-size=1366,860
) else if exist "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe" (
    start "" "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe" --app=http://127.0.0.1:4178 --window-size=1366,860
) else (
    start http://127.0.0.1:4178
)
