@echo off
title Scanlinks naar projectdatabase
cd /d "%~dp0"
echo ==============================================================
echo AMSTERDAM SCANLINKS NAAR PROJECTDATABASE
echo ==============================================================
echo.
echo Dit programma vraagt om TWEE databases:
echo.
echo 1. PROJECTDATABASE:
echo    kies de project.db van de notaris die je overdraagbaar wilt maken.
echo    Voor notaris 55 bijvoorbeeld:
echo    E:\test akte herkenning\projecten\55_frans_bruijningh\project.db
echo.
echo 2. CENTRALE SCANDATABASE:
echo    kies amsterdam_scans.sqlite
echo    Dit is de centrale database waarin de Amsterdam IIIF-links staan.
echo.
echo Na elke keuze wordt het volledige gekozen pad hieronder getoond.
echo.
pause
python -u KOPIEER_SCANLINKS_NAAR_PROJECT.py
echo.
echo Programma beeindigd.
pause
