@echo off
setlocal
chcp 65001 >nul
rem pushd statt cd: funktioniert auch auf Netzlaufwerken (\\NAS\...),
rem Windows vergibt dafuer voruebergehend einen Laufwerksbuchstaben.
pushd "%~dp0"
title Belegscanner

rem Python-Umgebung lokal auf diesem PC ablegen (schnell, auch wenn das
rem Programm auf einer NAS oder einem USB-Stick liegt).
set "VENV=%LOCALAPPDATA%\Belegscanner\.venv"
set "VPY=%VENV%\Scripts\python.exe"
set "VPYW=%VENV%\Scripts\pythonw.exe"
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
goto ende

:venv
%PY% -m venv "%VENV%"
if errorlevel 1 (
  echo FEHLER: Python-Umgebung konnte nicht angelegt werden.
  pause
  goto ende
)

:pruefen
"%VPY%" -c "import tkinter, PIL, openpyxl, winrt.windows.media.ocr" >nul 2>nul
if not errorlevel 1 goto start
echo Benoetigte Pakete werden installiert (Internet noetig, nur beim ersten Mal) ...
"%VPY%" -m pip install --disable-pip-version-check -q pillow openpyxl winrt-runtime winrt-Windows.Foundation winrt-Windows.Foundation.Collections winrt-Windows.Globalization winrt-Windows.Graphics.Imaging winrt-Windows.Media.Ocr winrt-Windows.Storage winrt-Windows.Storage.Streams
if errorlevel 1 (
  echo FEHLER: Pakete konnten nicht installiert werden. Internetverbindung pruefen.
  pause
  goto ende
)
"%VPY%" -m pip install --disable-pip-version-check -q pillow-heif >nul 2>nul
"%VPY%" -c "import tkinter" >nul 2>nul
if errorlevel 1 (
  echo FEHLER: tkinter fehlt. Python neu installieren und "tcl/tk and IDLE" anhaken.
  pause
  goto ende
)

:start
start "" "%VPYW%" "%~dp0belegscanner.py"

:ende
popd
