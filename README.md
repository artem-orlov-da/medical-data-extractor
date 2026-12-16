# Medical Data Extractor

Automatyczne przetwarzanie wyników badań z dokumentów PDF
do ustrukturyzowanego pliku Excel (XLSX).

## 1. Informacje o projekcie

| Informacja | Szczegóły |
|---|---|
| Autor | Artem Orlov |
| Status | Zakończony projekt demonstracyjny |
| Typ | Automatyzacja przetwarzania danych |
| Język programowania | Python |
| Metoda tworzenia | AI-Assisted Development |
| Dane testowe | Dane syntetyczne |

## 2. Cel projektu

Celem projektu jest automatyzacja procesu odczytywania
danych z dokumentów PDF, ich walidacji oraz zapisywania
w ujednoliconej strukturze pliku Excel.

Projekt powstał w ramach samodzielnie przeprowadzonej
symulacji zadania rekrutacyjnego.

Główne założenia:

- ograniczenie ręcznego przepisywania danych,
- zachowanie oryginalnych wartości,
- identyfikacja brakujących i niejednoznacznych danych,
- zapewnienie powtarzalności procesu,
- umożliwienie ręcznej weryfikacji wyników.

## 3. Funkcjonalności

- Automatyczne przetwarzanie wielu plików PDF.
- Obsługa układów tabelarycznych i blokowych.
- Identyfikacja pacjenta i daty badania.
- Ekstrakcja parametrów, wyników, jednostek
  i zakresów referencyjnych.
- Walidacja kompletności i formatu danych.
- Oznaczanie niejednoznacznych rekordów.
- Obsługa błędów odczytu dokumentów.
- Eksport danych do pliku XLSX.
- Filtrowanie wyników w Excelu.
- Wyróżnianie rekordów wymagających weryfikacji.
- Uruchamianie programu przez terminal lub plik BAT.

## 4. Wykorzystane technologie

| Technologia | Zastosowanie |
|---|---|
| Python | Logika programu |
| pdfplumber | Ekstrakcja tekstu z PDF |
| openpyxl | Tworzenie plików XLSX |
| Regular Expressions | Rozpoznawanie i walidacja danych |
| argparse | Obsługa argumentów programu |
| pathlib | Obsługa plików i katalogów |
| Windows Batch | Automatyzacja uruchamiania |
| Generatywna AI | Wsparcie procesu tworzenia kodu |

## 5. Struktura projektu

    Medical/
    ├── input/
    │   ├── badania_01.pdf
    │   ├── badania_02.pdf
    │   ├── badania_03.pdf
    │   └── badania_04.pdf
    ├── output/
    │   └── wyniki.xlsx
    ├── main.py
    ├── requirements.txt
    ├── uruchom.bat
    ├── .gitignore
    └── README.md

## 6. Schemat działania

    Dokumenty PDF
          |
          v
    Ekstrakcja tekstu
          |
          v
    Rozpoznawanie struktury dokumentu
          |
          v
    Ekstrakcja danych
          |
          v
    Walidacja danych
          |
          v
    Klasyfikacja OK / REVIEW
          |
          v
    Eksport do Excel (XLSX)

## 7. Struktura danych wynikowych

| Kolumna | Opis |
|---|---|
| Patient_ID | Identyfikator pacjenta |
| Examination_Date | Data badania |
| Parameter | Nazwa parametru |
| Result | Wynik badania |
| Unit | Jednostka pomiarowa |
| Reference_Range | Zakres referencyjny |
| Source_File | Nazwa pliku źródłowego |
| Status | Status walidacji |
| Comment | Informacja o wykrytym problemie |

## 8. Zasady przetwarzania danych

Program nie uzupełnia brakujących informacji na podstawie
przypuszczeń.

Oryginalne wartości, jednostki oraz zakresy referencyjne
są zachowywane z uwzględnieniem normalizacji zbędnych spacji.

Data badania jest zapisywana w formacie YYYY-MM-DD.

Wartości wynikowe są zapisywane jako tekst, co zapobiega
ich automatycznej interpretacji jako formuły programu Excel.

### Status OK

Rekord został rozpoznany i przeszedł zastosowane
reguły walidacji technicznej.

### Status REVIEW

Rekord wymaga ręcznej weryfikacji, między innymi
w przypadku:

- brakującego wyniku,
- brakującej jednostki,
- brakującego zakresu referencyjnego,
- niejednoznacznej wartości,
- problemu z identyfikacją pacjenta,
- problemu z rozpoznaniem daty,
- nierozpoznanej struktury danych,
- błędu odczytu dokumentu.

Status OK nie stanowi oceny medycznej ani gwarancji
bezbłędnej ekstrakcji danych.

## 9. Wymagania systemowe

- Python 3.10 lub nowszy.
- Biblioteki wymienione w requirements.txt.
- Program obsługujący pliki XLSX.
- Połączenie internetowe podczas instalacji bibliotek.

## 10. Instalacja

### Windows

    python -m venv .venv
    .venv\Scripts\activate
    pip install -r requirements.txt

### Linux / macOS

    python3 -m venv .venv
    source .venv/bin/activate
    pip install -r requirements.txt

## 11. Uruchomienie programu

Umieść dokumenty PDF w katalogu input.

Uruchom program:

    python main.py

Plik wynikowy zostanie zapisany w:

    output/wyniki.xlsx

Możliwe jest również wskazanie własnych ścieżek:

    python main.py --input inny_folder --output raport.xlsx

### Uruchomienie bez terminala — Windows

1. Upewnij się, że Python jest zainstalowany.
2. Umieść dokumenty PDF w katalogu input.
3. Uruchom plik uruchom.bat.

Skrypt automatycznie tworzy środowisko wirtualne,
jeżeli jeszcze nie istnieje, oraz instaluje wymagane
biblioteki, jeśli nie są dostępne.

Po zakończeniu przetwarzania otwiera plik wynikowy.

### Ważne

Każde uruchomienie nadpisuje wskazany plik wynikowy.

Przed rozpoczęciem przetwarzania należy zamknąć
plik wynikowy w programie Excel.

## 12. Wyniki testów

Do testowania wykorzystano cztery syntetyczne dokumenty PDF.

| Dokument | Rekordy | OK | REVIEW |
|---|---:|---:|---:|
| badania_01.pdf | 6 | 6 | 0 |
| badania_02.pdf | 6 | 6 | 0 |
| badania_03.pdf | 5 | 3 | 2 |
| badania_04.pdf | 8 | 7 | 1 |
| **Łącznie** | **25** | **22** | **3** |

### Wykryte nieprawidłowości

| Parametr | Problem | Status |
|---|---|---|
| Ferrytyna | Brak wyniku | REVIEW |
| Witamina D | Brak jednostki | REVIEW |
| Żelazo | Niejednoznaczna wartość | REVIEW |

Ponowne uruchomienie programu na dostarczonym zestawie
testowym potwierdziło zgodność wszystkich rekordów
z referencyjnym plikiem wynikowym.

Wyniki dotyczą wyłącznie dostarczonego zestawu testowego.

## 13. Ręczna weryfikacja

1. Otwórz plik wynikowy w programie Excel.
2. Przefiltruj kolumnę Status według wartości REVIEW.
3. Sprawdź opis problemu w kolumnie Comment.
4. Porównaj rekord z dokumentem wskazanym w Source_File.
5. Zapisz ewentualne poprawki w kopii pliku.

## 14. Ograniczenia

- Brak obsługi OCR.
- Obsługa ograniczonej liczby struktur dokumentów.
- Nowe układy PDF mogą wymagać rozszerzenia parsera.
- Możliwość wystąpienia błędnego dopasowania danych.
- Brak graficznego interfejsu użytkownika.
- Brak gwarancji poprawnego przetwarzania wszystkich PDF.
- Brak niezależnej weryfikacji skryptu BAT
  w środowisku testowym Windows.

## 15. Bezpieczeństwo i poufność

Dokumenty demonstracyjne zawierają dane syntetyczne.

Projekt nie jest przeznaczony do diagnostyki medycznej
ani do podejmowania decyzji klinicznych.

Program przetwarza dokumenty lokalnie i nie wymaga
przesyłania ich do zewnętrznych usług AI.

## 16. Wykorzystanie generatywnej AI

Projekt został opracowany z wykorzystaniem generatywnej AI
jako narzędzia wspierającego proces programowania.

Mój zakres odpowiedzialności obejmował:

- analizę wymagań,
- określenie struktury danych wynikowych,
- projektowanie przebiegu procesu,
- definiowanie reguł walidacji,
- kierowanie pracą asystenta AI,
- weryfikację wyników,
- identyfikację problemów,
- przygotowanie rozwiązania do uruchomienia.

AI wspierała tworzenie i modyfikowanie kodu źródłowego.

## 17. Demonstracja wideo

Demonstracja procesu przetwarzania dokumentów
z wykorzystaniem ProjectViewer i Medical Data Extractor.

### Wyniki demonstracji

- przetworzenie 4 syntetycznych dokumentów medycznych PDF,
- wyodrębnienie 25 rekordów,
- 22 rekordy ze statusem OK,
- 3 rekordy ze statusem REVIEW, wymagające ręcznej weryfikacji,
- wygenerowanie uporządkowanego pliku Excel,
- zachowanie informacji o plikach źródłowych.

[▶ Zobacz demonstrację wideo](https://drive.google.com/file/d/1Y46jP-OhAit5jt2ahH9pVVMHhucb-VSI/view?usp=sharing)

Wszystkie dane medyczne wykorzystane w demonstracji
są syntetyczne. Nie przetwarzano ani nie udostępniano
rzeczywistych danych pacjentów.

## 18. Autor

**Artem Orlov**

Data Analytics Student | Business Process Automation |
AI-Assisted Development

GitHub: https://github.com/artem-orlov-da