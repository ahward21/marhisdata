@echo off
chcp 65001 >nul
setlocal EnableExtensions
title MarHisData - Installer
cd /d "%~dp0"

echo ======================================================================
echo    MarHisData - Installer (code, Python packages, project data, graph)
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
"%PY%" -m pip install openpyxl Pillow kuzu==0.11.3 urllib3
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
echo ----------------------------------------------------------------------
echo  Project data: reuse what is already on this computer, download the rest
echo ----------------------------------------------------------------------
"%PY%" tools\setup_data.py
if errorlevel 1 goto fail

rem --------------------------------------------- 5. Name matching & graph
:graph
echo.
set "REBUILD=0"
if exist "projecten\.data_changed" set "REBUILD=1"
if not exist "entity_resolution.sqlite" set "REBUILD=1"
if not exist "maritime_knowledge_graph.kuzu" set "REBUILD=1"
if "%REBUILD%"=="0" (
  echo [OK] Name matching and knowledge graph are up to date.
  goto done
)
echo Building name matching and the knowledge graph for all projects.
echo This takes about 15 minutes with all notaries; it only runs when the data changed.
set /p dobuild="Build now? [Y/N]: "
if /i not "%dobuild%"=="Y" (
  echo Skipped. Run option 8 and then 7 in START_MARITIME_SYSTEM.bat later.
  goto done
)
"%PY%" entity_resolution.py
if errorlevel 1 goto fail
"%PY%" ingest_kuzu_graph.py
if errorlevel 1 goto fail
del "projecten\.data_changed" >nul 2>nul
echo [OK] Name matching and knowledge graph built.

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
