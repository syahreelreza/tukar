@echo off
where node >nul 2>nul || (echo Please install Node.js from https://nodejs.org first. & pause & exit /b)
start "" http://localhost:5180
node "%~dp0server.mjs"
pause
