@echo off
title Cartera Extractor - Instalar dependencias
cd /d "%~dp0"

echo ============================================
echo   Instalando dependencias (Node.js)...
echo ============================================
echo.

call npm install

echo.
echo ============================================
echo   Listo. Ahora podes correr INICIAR.bat
echo ============================================
echo.
pause
