@echo off
title Akteherkenning v29.713
echo Akteherkenning v29.713
cd /d "%~dp0"
echo Vrije lokale poort wordt automatisch gekozen.
echo Bronbestanden worden niet gewijzigd. Stoppen: Ctrl+C
echo ----------------------------------------
python app.py
pause
