@echo off
chcp 65001 >nul
title ORGANIZADOR DE REPORTES EXCEL
cd /d "%~dp0"
echo ====================================================================
echo   INICIANDO ORGANIZADOR DE REPORTES EXCEL (STREAMLIT)...
echo   Se abrira automaticamente en su navegador (http://localhost:8502)
echo ====================================================================
echo.
streamlit run app.py
pause
