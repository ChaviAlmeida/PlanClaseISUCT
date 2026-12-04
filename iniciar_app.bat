@echo off
title PlanClase AI - Automatizador de Planes de Clase
echo ========================================================
echo   Iniciando PlanClase AI (Streamlit + Google Gemini)
echo ========================================================
echo.
cd /d "%~dp0"
python run_app.py
if errorlevel 1 pause
