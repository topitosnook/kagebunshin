@echo off
title Enviador de Archivos por Mail
cd /d "%~dp0"
python server.py
if errorlevel 1 (
    echo.
    echo Hubo un problema al iniciar la aplicacion.
    echo Verifica que Python este instalado ^(ver LEEME.md^).
    pause
)
