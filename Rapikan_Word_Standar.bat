@echo off
chcp 65001 >nul
title Standar Format Word - Offline Formatter

set "SCRIPT_DIR=%~dp0"
set "PY_SCRIPT=%SCRIPT_DIR%standar_format_word_offline.py"

if exist "C:\Program Files\Python313\python.exe" (
    set "PYTHON_EXE=C:\Program Files\Python313\python.exe"
) else (
    set "PYTHON_EXE=python"
)

"%PYTHON_EXE%" "%PY_SCRIPT%" %*
if errorlevel 1 (
    echo.
    echo Terjadi kendala saat memproses file. Silakan baca pesan di atas.
    pause
)
