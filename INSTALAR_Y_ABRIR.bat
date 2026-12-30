@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==========================================
echo   PHOTORec ORGANIZER - INSTALADOR
echo ==========================================
where py >nul 2>nul
if errorlevel 1 (
  echo No se encontro Python Launcher.
  echo Instala Python desde https://www.python.org/downloads/windows/
  pause
  exit /b 1
)
echo.
echo Instalando dependencias para el mismo Python que ejecutara el programa...
py -3.13 -m pip install --upgrade pip
py -3.13 -m pip install pymupdf openpyxl
if errorlevel 1 (
  echo.
  echo Fallo la instalacion con Python 3.13. Intentando con el Python predeterminado...
  py -m pip install pymupdf openpyxl
)
echo.
echo Abriendo PhotoRec Organizer...
py -3.13 PhotoRec_Organizer.py
if errorlevel 1 py PhotoRec_Organizer.py
echo.
pause
