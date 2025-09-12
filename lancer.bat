@echo off
REM OneNote Explorer - Script de demarrage Windows
REM Double-cliquez sur ce fichier pour lancer l'application

title OneNote Explorer - Demarrage

echo ========================================
echo   OneNote Explorer - Lancement Windows
echo ========================================
echo.

REM Verification Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ❌ Python n'est pas installe ou non trouve dans PATH
    echo.
    echo Telechargez Python depuis: https://python.org/downloads
    echo Assurez-vous de cocher "Add Python to PATH"
    pause
    exit /b 1
)

echo ✅ Python detecte
echo.

REM Verification des fichiers
if not exist "start.py" (
    echo ❌ Fichier start.py manquant
    echo Assurez-vous d'etre dans le bon dossier
    pause
    exit /b 1
)

echo 📦 Lancement de l'application...
echo.

REM Lancement
python start.py

echo.
echo Application fermee. 
pause