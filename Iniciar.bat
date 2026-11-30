@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  py -3 -m venv .venv
  if errorlevel 1 goto falha
)
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto falha
start "Monitor TOTVS" .venv\Scripts\python.exe monitor.py
.venv\Scripts\python.exe -m streamlit run app.py --server.address localhost
exit /b
:falha
echo Confira a instalacao do Python e a conexao para instalar as dependencias.
pause
