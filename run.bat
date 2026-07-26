@echo off
chcp 65001 > nul
title HWP to HWPX Converter
echo Starting HWP to HWPX Converter...
python "%~dp0hwp2hwpx_gui.py"
if %errorlevel% neq 0 (
    echo.
    echo Program exited with error code %errorlevel%.
    pause
)
