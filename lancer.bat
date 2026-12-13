@echo off
chcp 65001 >nul
title Outil de refacturation - Explorateur Excel
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    where py >nul 2>nul
    if errorlevel 1 (
        echo.
        echo Python n'est pas installe sur cet ordinateur.
        echo 1. Telechargez-le ici : https://www.python.org/downloads/
        echo 2. Pendant l'installation, COCHEZ la case "Add python.exe to PATH".
        echo 3. Relancez ensuite ce fichier lancer.bat.
        echo.
        pause
        exit /b 1
    )
    set "PY=py"
) else (
    set "PY=python"
)

echo Installation des dependances (a faire une seule fois)...
%PY% -m pip install -r requirements.txt

echo.
echo Lancement de l'interface... Le navigateur va s'ouvrir tout seul.
echo Pour arreter l'application : fermez cette fenetre ou faites Ctrl+C.
echo.
start "" http://127.0.0.1:5000/explorateur
%PY% app.py
pause
