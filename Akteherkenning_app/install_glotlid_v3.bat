@echo off
title Installeer GlotLID V3
cd /d "%~dp0"
echo.
echo Installeert fastText en Hugging Face downloader in de actieve Python.
echo NumPy wordt NIET teruggezet; v29.137 vermijdt de incompatibele fastText k-groter-dan-1 route.
python -m pip install --upgrade fasttext-wheel huggingface_hub
if errorlevel 1 goto fout
if not exist models\glotlid mkdir models\glotlid
python -c "from huggingface_hub import hf_hub_download; import shutil; p=hf_hub_download(repo_id='cis-lmu/glotlid',filename='model_v3.bin'); shutil.copy2(p,r'models\glotlid\model_v3.bin'); print('GlotLID V3 gereed:',p)"
if errorlevel 1 goto fout
echo.
echo Gereed. Het model staat in models\glotlid\model_v3.bin
pause
exit /b 0
:fout
echo.
echo Installatie mislukt. Controleer internetverbinding en Python/pip.
pause
exit /b 1
