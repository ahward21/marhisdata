@echo off
chcp 65001 >nul
setlocal EnableExtensions
title MarHisData - Installer
cd /d "%~dp0"

echo ======================================================================
echo    MarHisData - Installer
echo ======================================================================
echo.

rem ---------------------------------------------------------------- 1. Python
set "SYSPY="
where py >nul 2>nul && set "SYSPY=py -3"
if not defined SYSPY where python >nul 2>nul && set "SYSPY=python"
if defined SYSPY goto check_version

echo [!] Python was not found.
echo     Install Python 3.12 (64-bit) and tick "Add python.exe to PATH":
echo     https://www.python.org/downloads/
echo.
where winget >nul 2>nul || goto no_python
set /p dowinget="Install Python 3.12 now via winget? [Y/N]: "
if /i not "%dowinget%"=="Y" goto no_python
winget install -e --id Python.Python.3.12 --accept-package-agreements
echo.
echo Python installed. Close this window and run INSTALL.bat again.
pause
exit /b 0
:no_python
pause
exit /b 1

:check_version
%SYSPY% -c "import sys; sys.exit(0 if sys.version_info>=(3,10) else 1)"
if errorlevel 1 (
  echo [!] Python 3.10 or newer is required. Found:
  %SYSPY% --version
  pause
  exit /b 1
)
for /f "delims=" %%v in ('%SYSPY% --version') do echo [OK] %%v

rem ------------------------------------------------- 2. Virtual environment
if exist ".venv\Scripts\python.exe" goto venv_ok
echo.
echo Creating virtual environment in .venv ...
%SYSPY% -m venv .venv
if errorlevel 1 goto fail
:venv_ok
set "PY=%~dp0.venv\Scripts\python.exe"
echo [OK] Virtual environment: .venv

echo.
echo Installing Python packages ...
"%PY%" -m pip install --upgrade pip --quiet
"%PY%" -m pip install openpyxl Pillow kuzu==0.11.3
if errorlevel 1 goto fail
echo [OK] Core packages installed.

rem --------------------------------------------- 3. Optional: GlotLID model
echo.
if exist "Akteherkenning_app\models\glotlid\model_v3.bin" (
  echo [OK] GlotLID language model already present.
  goto data
)
echo Optional: language analysis ("Taalanalyse") needs the GlotLID V3 model (~1.7 GB download).
set /p doglot="Install language analysis now? [Y/N]: "
if /i not "%doglot%"=="Y" goto data
"%PY%" -m pip install fasttext-wheel==0.9.2 huggingface_hub
if errorlevel 1 goto fail
if not exist "Akteherkenning_app\models\glotlid" mkdir "Akteherkenning_app\models\glotlid"
"%PY%" -c "from huggingface_hub import hf_hub_download; import shutil; p=hf_hub_download(repo_id='cis-lmu/glotlid',filename='model_v3.bin'); shutil.copy2(p,r'Akteherkenning_app\models\glotlid\model_v3.bin'); print('[OK] GlotLID V3 ready')"
if errorlevel 1 goto fail

rem ------------------------------------------------------ 4. Project data
:data
echo.
set "MISSING=0"
for %%P in (55_frans_bruijningh 59_pieter_capoen 85_jacob_van_loosdrecht 119_vincent_swanenburgh) do (
  if not exist "projecten\%%P\project.db" set "MISSING=1"
)
if "%MISSING%"=="0" (
  echo [OK] All 4 project databases present.
  goto graph
)
echo Project databases are missing (about 1.7 GB in total).
where gh >nul 2>nul || goto data_manual
gh auth status >nul 2>nul || (
  echo GitHub CLI is installed but not logged in. Run:  gh auth login
  goto data_manual
)
set /p dodata="Download them now from the GitHub release? [Y/N]: "
if /i not "%dodata%"=="Y" goto data_manual
if not exist "projecten\_download" mkdir "projecten\_download"
gh release download data-v1 --repo ahward21/marhisdata --pattern "*.zip" --dir "projecten\_download" --skip-existing
if errorlevel 1 goto data_manual
echo Extracting ...
powershell -NoProfile -Command "Get-ChildItem 'projecten\_download\*.zip' | ForEach-Object { Expand-Archive -LiteralPath $_.FullName -DestinationPath 'projecten' -Force }"
if errorlevel 1 goto fail
rmdir /s /q "projecten\_download"
echo [OK] Project databases installed.
goto graph

:data_manual
echo.
echo   Manual option: copy the notary folders into  projecten\
echo   (see projecten\README.md). You can re-run INSTALL.bat afterwards.
goto done

rem --------------------------------------------- 5. Name matching & graph
:graph
if exist "entity_resolution.sqlite" (
  echo [OK] Name matching database present.
) else (
  echo.
  echo Running probabilistic name matching ^& triangulation ^(~30 s^) ...
  "%PY%" entity_resolution.py
  if errorlevel 1 goto fail
)
if exist "maritime_knowledge_graph.kuzu" (
  echo [OK] Knowledge graph present.
  goto done
)
echo.
echo Building knowledge graph from the project databases ^(~25 s^) ...
"%PY%" ingest_kuzu_graph.py
if errorlevel 1 goto fail

:done
echo.
echo ======================================================================
echo    Installation finished. Start the program with:
echo        START_MARITIME_SYSTEM.bat
echo ======================================================================
pause
exit /b 0

:fail
echo.
echo [X] Installation failed. Check the messages above (internet connection, Python/pip).
pause
exit /b 1
