@echo off
chcp 65001 >nul
title Pasadena Flowers - Compartir en la red
cd /d "%~dp0"
python -m pip install --quiet --disable-pip-version-check -r requirements.txt
python scripts\servidor.py --puerto 8080
pause
