@echo off
title Support Hub
powershell -NoProfile -ExecutionPolicy Bypass -Command "irm __BASE_URL__/install.ps1 | iex"
echo.
pause
