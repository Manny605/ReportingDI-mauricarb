@echo off
chcp 65001 >nul 2>&1
title Mauricarb — Gestion des Réclamations
cd /d "%~dp0"
cls

echo.
echo  ================================================
echo   MAURICARB  -  Gestion des Reclamations
echo  ================================================
echo.
echo   Demarrage en cours...
echo   Le navigateur va s'ouvrir automatiquement.
echo.
echo   NE PAS FERMER CETTE FENETRE.
echo   Pour quitter l'application : fermez cette fenetre.
echo.
echo  ================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo   ERREUR : Python n'est pas installe sur ce poste.
    echo   Contactez votre administrateur informatique.
    echo.
    pause
    exit /b 1
)

python app.py

echo.
echo   L'application a ete arretee.
pause
