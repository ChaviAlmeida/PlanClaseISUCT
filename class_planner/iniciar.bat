@echo off
title PEA Class Planner - Planificacion de Clases
echo ============================================================
echo   PEA Class Planner - Iniciando aplicacion...
echo   Desarrollado por Javier Almeida
echo ============================================================
cd /d "%~dp0"
python -m streamlit run app.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Error al iniciar la aplicacion con Python.
    pause
)
