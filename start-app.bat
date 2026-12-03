@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Starting PTSS Plant GIS on http://localhost:3847 ...
start "" "http://localhost:3847"
node server.js
pause
