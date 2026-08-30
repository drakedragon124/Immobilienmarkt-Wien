@echo off
REM Startet den willhaben-Scraper unter Windows.
REM Doppelklick genuegt - dieses Fenster bleibt am Ende offen.
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo  Willhaben Scraper
echo ============================================
echo.

REM Python finden: erst der Launcher "py", dann "python".
where py >nul 2>&1
if %errorlevel%==0 (
    set PYTHON=py
) else (
    where python >nul 2>&1
    if %errorlevel%==0 (
        set PYTHON=python
    ) else (
        echo FEHLER: Python wurde nicht gefunden.
        echo.
        echo Bitte Python von https://www.python.org/downloads/ installieren
        echo und dabei "Add python.exe to PATH" ankreuzen.
        echo.
        pause
        exit /b 1
    )
)

echo Verwende: %PYTHON%
%PYTHON% --version
echo.

echo Installiere Abhaengigkeiten...
%PYTHON% -m pip install --quiet --upgrade requests beautifulsoup4 pandas openpyxl
echo.

echo Starte Scraper...
echo.
%PYTHON% willhaben_scraper.py %*

echo.
pause
