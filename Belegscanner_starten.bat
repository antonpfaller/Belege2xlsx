@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
title Belegscanner

set "VPY=%~dp0.venv\Scripts\python.exe"
set "VPYW=%~dp0.venv\Scripts\pythonw.exe"
if exist "%VPY%" goto pruefen

echo Erster Start: Einrichtung wird vorbereitet (einmalig, ca. 1-2 Minuten) ...
set "PY="
py -3 --version >nul 2>nul && set "PY=py -3"
if defined PY goto venv
python --version >nul 2>nul && set "PY=python"
if defined PY goto venv
echo.
echo FEHLER: Python wurde nicht gefunden.
echo Bitte Python von https://www.python.org/downloads/ installieren
echo und bei der Installation "Add python.exe to PATH" anhaken.
echo Danach diese Datei erneut starten.
pause
goto :eof

:venv
%PY% -m venv "%~dp0.venv"
if errorlevel 1 (
  echo FEHLER: Python-Umgebung konnte nicht angelegt werden.
  pause
  goto :eof
)

:pruefen
"%VPY%" -c "import tkinter, PIL, openpyxl, winrt.windows.media.ocr" >nul 2>nul
if not errorlevel 1 goto start
echo Benoetigte Pakete werden installiert (Internet noetig, nur beim ersten Mal) ...
"%VPY%" -m pip install --disable-pip-version-check -q pillow openpyxl winrt-runtime winrt-Windows.Foundation winrt-Windows.Foundation.Collections winrt-Windows.Globalization winrt-Windows.Graphics.Imaging winrt-Windows.Media.Ocr winrt-Windows.Storage winrt-Windows.Storage.Streams
if errorlevel 1 (
  echo FEHLER: Pakete konnten nicht installiert werden. Internetverbindung pruefen.
  pause
  goto :eof
)
"%VPY%" -m pip install --disable-pip-version-check -q pillow-heif >nul 2>nul
"%VPY%" -c "import tkinter" >nul 2>nul
if errorlevel 1 (
  echo FEHLER: tkinter fehlt. Python neu installieren und "tcl/tk and IDLE" anhaken.
  pause
  goto :eof
)

:start
start "" "%VPYW%" "%~dp0belegscanner.py"
