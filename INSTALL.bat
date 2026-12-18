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
rem kuzu 0.11.3 has ready-made Windows packages for 64-bit Python 3.10 - 3.13 only.
rem On newer versions (3.14+) pip tries to compile it and fails.
rem 3.12 is preferred: language analysis (fasttext-wheel) does not support 3.13.
set "PYCHECK=import sys; sys.exit(0 if sys.version_info[:2] in ((3,10),(3,11),(3,12),(3,13)) and sys.maxsize>2**32 else 1)"
rem Only look for installed versions; do not let the py launcher download one by itself.
set "PYTHON_MANAGER_AUTOMATIC_INSTALL=false"
set "WINGET_DONE="

rem Keep an existing environment if its Python version is supported.
if not exist ".venv\Scripts\python.exe" goto find_python
".venv\Scripts\python.exe" -c "%PYCHECK%" >nul 2>nul
if not errorlevel 1 goto venv_ok
echo [!] The existing .venv uses an unsupported Python version and will be recreated.

:find_python
set "SYSPY="
for %%V in (3.12 3.11 3.10 3.13) do if not defined SYSPY call :try_python %%V
if defined SYSPY goto python_ok
python -c "%PYCHECK%" >nul 2>nul
if not errorlevel 1 set "SYSPY=python"
if defined SYSPY goto python_ok

echo [!] No suitable Python found. MarHisData needs 64-bit Python 3.10 - 3.13 (3.12 recommended).
echo     Python 3.14 and newer do not work yet. You can keep them installed next to 3.12.
echo     Download Python 3.12: https://www.python.org/downloads/release/python-31210/
echo.
if defined WINGET_DONE goto no_python
where winget >nul 2>nul
if errorlevel 1 goto no_python
set "dowinget="
set /p dowinget="Install Python 3.12 now via winget? [Y/N]: "
if /i not "%dowinget%"=="Y" goto no_python
winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
set "WINGET_DONE=1"
echo.
goto find_python
:no_python
echo Install Python 3.12 and run INSTALL.bat again.
pause
exit /b 1

:python_ok
for /f "delims=" %%v in ('%SYSPY% --version') do echo [OK] %%v

rem ------------------------------------------------- 2. Virtual environment
if exist "%~dp0.venv" rmdir /s /q "%~dp0.venv"
if exist "%~dp0.venv" (
  echo [!] Could not remove the old .venv folder. Close MarHisData and run INSTALL.bat again.
  goto fail
)
echo.
echo Creating virtual environment in .venv ...
%SYSPY% -m venv .venv
if errorlevel 1 goto fail
:venv_ok
set "PY=%~dp0.venv\Scripts\python.exe"
for /f "delims=" %%v in ('.venv\Scripts\python.exe --version') do echo [OK] Virtual environment: .venv (%%v)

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
"%PY%" -c "import sys; sys.exit(0 if sys.version_info[:2] in ((3,10),(3,11),(3,12)) else 1)"
if errorlevel 1 (
  echo [!] Language analysis skipped: it needs Python 3.10 - 3.12.
  echo     To use it, install Python 3.12, delete the .venv folder and run INSTALL.bat again.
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

rem Sets SYSPY if Python version %1 is installed and usable.
:try_python
py -%1 -c "%PYCHECK%" >nul 2>nul
if not errorlevel 1 set "SYSPY=py -%1"
if defined SYSPY exit /b 0
set "PYDIR=%~1"
set "PYDIR=%LocalAppData%\Programs\Python\Python%PYDIR:.=%"
if not exist "%PYDIR%\python.exe" exit /b 0
"%PYDIR%\python.exe" -c "%PYCHECK%" >nul 2>nul
if not errorlevel 1 set SYSPY="%PYDIR%\python.exe"
exit /b 0
