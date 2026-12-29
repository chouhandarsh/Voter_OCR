@echo off
title Chunavwala Converter
echo Starting Chunavwala Converter...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0start_chunavwala.ps1"
if errorlevel 1 (
    echo.
    echo Could not start the app. Read the error above.
    pause
)
