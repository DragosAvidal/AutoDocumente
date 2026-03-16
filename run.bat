@echo off
REM ============================================
REM AutoDocumente - Launcher Windows (dev mode)
REM ============================================
REM Instaleaza dependentele si porneste aplicatia.
REM Browserul se deschide automat.

echo Instalez dependentele...
pip install -r requirements.txt >nul 2>&1

echo Pornesc AutoDocumente...
python app.py
pause
