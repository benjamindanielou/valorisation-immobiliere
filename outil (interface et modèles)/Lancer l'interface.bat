@echo off
rem Double-cliquer ce fichier ouvre l'interface des trois modèles dans le navigateur.
rem Laisser la fenêtre noire ouverte pendant l'utilisation ; la fermer pour arrêter.
cd /d "%~dp0"
python interface.py
pause
