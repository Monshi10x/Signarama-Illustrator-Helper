@echo off
rem Double-click to copy saved files into the installed panel (same as npm run dev).
title Signarama Helper dev
cd /d "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo Node.js is not installed. Get it from https://nodejs.org and try again.
  pause
  exit /b 1
)
echo Close this window to stop.
node scripts\dev.js %*
if errorlevel 1 pause
