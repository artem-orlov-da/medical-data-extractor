@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo Tworzenie srodowiska...
    python -m venv .venv 2>nul || py -m venv .venv
)
if not exist ".venv\Scripts\python.exe" (
    echo BLAD: nie znaleziono Pythona. Zainstaluj Python 3.10 lub nowszy.
    goto end
)
".venv\Scripts\python.exe" -c "import pdfplumber, openpyxl" 2>nul
if errorlevel 1 (
    echo Instalacja bibliotek, wymagany internet...
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo BLAD: instalacja bibliotek nie powiodla sie.
        goto end
    )
)
".venv\Scripts\python.exe" main.py
if errorlevel 1 (
    echo BLAD: przetwarzanie nie powiodlo sie. Sprawdz komunikat powyzej.
    goto end
)
start "" "output\wyniki.xlsx"
:end
pause
