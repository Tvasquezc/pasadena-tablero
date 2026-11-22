@echo off
chcp 65001 >nul
title Pasadena Flowers - Tablero
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo No se encontro Python. Instalalo desde https://www.python.org/downloads/ marcando "Add python.exe to PATH".
  pause
  exit /b 1
)
echo Instalando/verificando dependencias...
python -m pip install --quiet --disable-pip-version-check -r requirements.txt
echo Leyendo el Excel...
python scripts\actualizar.py
start "" "%~dp0index.html"
python scripts\actualizar.py --auto
pause
