@echo off
chcp 65001 >nul
title Pasadena Flowers - Publicacion automatica en GitHub
cd /d "%~dp0"
python -m pip install --quiet --disable-pip-version-check -r requirements.txt
python scripts\publicar.py
pause
