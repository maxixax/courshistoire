@echo off
setlocal
set PYTHONUTF8=1
cd /d "%~dp0"
title Exercices SES - decodes.fr

if not exist ".venv\Scripts\python.exe" (
  echo Le programme n'est pas installe. Lance d'abord INSTALLER.bat.
  pause
  exit /b 1
)

".venv\Scripts\python.exe" -c "import fitz" 2>nul
if errorlevel 1 (
  echo Installation de la lecture PDF (une seule fois)...
  ".venv\Scripts\python.exe" -m pip install --quiet pymupdf
)

".venv\Scripts\python.exe" EXERCICES_SES.py
set EXIT_CODE=%ERRORLEVEL%
echo.
if "%EXIT_CODE%"=="0" echo Termine ! Regarde le dossier Exercices_SES.
if not "%EXIT_CODE%"=="0" echo Erreur (code %EXIT_CODE%). Relance ou verifie ta connexion internet.
pause
exit /b %EXIT_CODE%
