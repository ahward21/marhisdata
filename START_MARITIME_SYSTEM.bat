@echo off
chcp 65001 >nul
title Maritime Deeds ^& Knowledge Graph Launcher
cd /d "%~dp0"
set "PY=python"
if exist "%~dp0.venv\Scripts\python.exe" set "PY=%~dp0.venv\Scripts\python.exe"

:menu
cls
echo ======================================================================
echo    MARITIME HISTORICAL DEEDS ^& KNOWLEDGE GRAPH (MarHisData)
echo ======================================================================
echo    Workspace : %~dp0
echo    Notaries  : every project in projecten\ (24, 41, 54, 55, 59, 85, 119 with Appie's December data)
echo    Names     : Appie's canonical names per notary, linked across notaries by option 8
echo ======================================================================
echo.
echo    [1] Start Main Web Application (Viewer, Knowledge Graph, Name Matching - EN / NL)
echo    [2] Knowledge Graph: Show Summary Statistics
echo    [3] Knowledge Graph: List Shipwreck Dossiers (Wrecks)
echo    [4] Knowledge Graph: Search for a Ship
echo    [5] Knowledge Graph: Search for a Skipper
echo    [6] Knowledge Graph: Run a Custom Cypher Query
echo    [7] Rebuild Knowledge Graph from all notary projects (~20s)
echo    [8] Run Probabilistic Name Matching ^& Triangulation (~15 min for 7 notaries)
echo    [Q] Quit
echo.
set /p choice="Select an option [1-8 or Q]: "

if /i "%choice%"=="1" goto start_web
if /i "%choice%"=="2" goto kg_stats
if /i "%choice%"=="3" goto kg_wrecks
if /i "%choice%"=="4" goto kg_ship
if /i "%choice%"=="5" goto kg_skipper
if /i "%choice%"=="6" goto kg_cypher
if /i "%choice%"=="7" goto kg_rebuild
if /i "%choice%"=="8" goto er_run
if /i "%choice%"=="Q" goto end
goto menu

:start_web
echo.
echo Starting Akteherkenning Web Server...
echo (Your browser will open automatically. Tip: Click "EN" for English, "Knowledge Graph", or "Name Matching"!)
echo (Press Ctrl+C to stop the server when finished.)
echo ----------------------------------------------------------------------
pushd "%~dp0Akteherkenning_app"
"%PY%" app.py
popd
pause
goto menu

:kg_stats
echo.
"%PY%" "%~dp0query_graph.py" --stats
echo.
pause
goto menu

:kg_wrecks
echo.
"%PY%" "%~dp0query_graph.py" --wrecks --limit 30
echo.
pause
goto menu

:kg_ship
echo.
set /p shipq="Enter ship name (e.g. Liefde, Hoop, Oliphant): "
echo.
"%PY%" "%~dp0query_graph.py" --ship "%shipq%"
echo.
pause
goto menu

:kg_skipper
echo.
set /p skipq="Enter skipper name (e.g. Pietersz, Roos, Severijns): "
echo.
"%PY%" "%~dp0query_graph.py" --skipper "%skipq%"
echo.
pause
goto menu

:kg_cypher
echo.
echo Example: MATCH (s:Ship)^<-[:MENTIONS_SHIP]-(d:Deed {is_wreck: true}) RETURN s.name, d.id, d.year LIMIT 10
set /p cypherq="Enter Cypher query: "
echo.
"%PY%" "%~dp0query_graph.py" --cypher "%cypherq%"
echo.
pause
goto menu

:kg_rebuild
echo.
"%PY%" "%~dp0ingest_kuzu_graph.py"
echo.
pause
goto menu

:er_run
echo.
"%PY%" "%~dp0entity_resolution.py"
echo.
pause
goto menu

:end
exit /b 0
