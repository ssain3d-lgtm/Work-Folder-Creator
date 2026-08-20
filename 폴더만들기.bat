@echo off
chcp 65001 > nul
title Work Folder Creator
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\create_folders.ps1"
echo.
pause
