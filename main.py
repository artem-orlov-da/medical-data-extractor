"""Przetwarzanie wyników badań laboratoryjnych: PDF -> XLSX."""
import argparse
import re
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

COLUMNS = ["Patient_ID", "Examination_Date", "Parameter", "Result", "Unit",
           "Reference_Range", "Source_File", "Status", "Comment"]

# Warianty nagłówków tabel. Nową nazwę kolumny wystarczy dopisać tutaj.
HEADERS = {
    "parametr": "Parameter", "badanie": "Parameter",
    "wynik": "Result", "rezultat": "Result",
    "jednostka": "Unit",
    "zakres": "Reference_Range", "norma": "Reference_Range",
}

ID_PATTERNS = [
    r"(?:ID pacjenta|Identyfikator pacjenta|Nr pacjenta|Patient[ _]ID)[ \t]*[:#][ \t]*([A-Za-z0-9\-/_]+)",
    r"PESEL[ \t]*:?[ \t]*(\d{11})\b",
]

DATE = r"(\d{4}-\d{2}-\d{2}|\d{1,2}[./-]\d{1,2}[./-]\d{4})"
DATE_PATTERN = r"(?:Data badania|Data wykonania(?: badania)?|Examination date)[ \t]*:?[ \t]*" + DATE

NUM = r"\d+(?:[.,]\d+)?"
RANGE = rf"(?:[<>≤≥]\s?{NUM}|{NUM}\s?[-–]\s?{NUM})"
WORDS = r"ujemny|dodatni|nieobecne|obecne"
# Wzorce pól w wierszu tabeli. Wynik celowo dopuszcza np. "12,8?" lub "—",
# aby taki wiersz został odczytany i oznaczony, a nie pominięty.
FIELDS = {
    "Parameter": r"(?P<Parameter>.+?)",
    "Result": rf"(?P<Result>(?:[<>≤≥]\s?)?\d[\d.,?*]*|—|–|-|\?|{WORDS})",
    "Unit": r"(?P<Unit>(?=\S*[A-Za-zµμ%])\S+)",
    "Reference_Range": rf"(?P<Reference_Range>{RANGE})",
}
FOOTER = re.compile(r"^(MATERIAŁ SYNTETYCZNY|Strona \d+\s*/\s*\d+)", re.IGNORECASE)


# Linie, które na pewno nie są wynikami. Musi pasować CAŁA linia.
# Każda inna niewykorzystana linia trafia do REVIEW.
IGNORED = [
    r"Laboratorium \w+",
    r"Wyniki badań laboratoryjnych",
    r"(?:ID pacjenta|Identyfikator pacjenta|Nr pacjenta|Patient[ _]ID)\s*[:#]\s*[A-Za-z0-9\-/_]+",
    r"PESEL\s*:?\s*\d{11}",
    rf"(?:Data badania|Data wykonania(?: badania)?|Examination date)\s*:?\s*{DATE}",
    r"Morfologia krwi|Biochemia|Hormony i witaminy|Badania dodatkowe",
]


def is_ignored(line):
    return bool(FOOTER.match(line)) or any(
        re.fullmatch(pattern, line, re.IGNORECASE) for pattern in IGNORED)


def clean(value):
    """Usuwa tylko zbędne białe znaki, nie zmienia treści."""
    return " ".join(str(value or "").split())


def find_patient_id(text):
    for pattern in ID_PATTERNS:  # kolejność oznacza priorytet
        found = set(re.findall(pattern, text, re.IGNORECASE))
        if len(found) == 1:
            return found.pop(), None
        if len(found) > 1:
            return "", "Kilka różnych identyfikatorów pacjenta"
    return "", "Brak identyfikatora pacjenta"


def normalize_date(raw):
    """Zwraca (data RRRR-MM-DD, problem). Przy wątpliwości zostawia oryginał."""
    if "/" in raw:
        first, second, _ = raw.split("/")
        if int(first) <= 12 and int(second) <= 12 and int(first) != int(second):
            return raw, "Niejednoznaczny format daty (dzień/miesiąc)"
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m-%d"), None
        except ValueError:
            pass
    return raw, "Nierozpoznany format daty"


def find_date(text):
    found = set(re.findall(DATE_PATTERN, text, re.IGNORECASE))
    if not found:
        return "", "Brak jednoznacznie opisanej daty badania"
    if len(found) > 1:
        return "", "Kilka różnych dat badania"
    return normalize_date(found.pop())


def header_pattern(line):
    """Dla linii nagłówka buduje wzorzec wiersza zgodny z kolejnością kolumn."""
    order = [HEADERS.get(word) for word in line.lower().split()]
    if None in order or len(set(order)) != 4 or len(order) != 4 or order[0] != "Parameter":
        return None
    pattern = FIELDS["Parameter"]
    for field in order[1:]:
        part = r"\s+" + FIELDS[field]
        pattern += f"(?:{part})?" if field == "Unit" else part  # jednostki może brakować
    return re.compile(f"^{pattern}$", re.IGNORECASE)


def unrecognized(line):
    return {"_problem": f"Nierozpoznana linia: '{line}'"}


def parse_table(lines):
    """Układ tabelaryczny: nagłówek kolumn, a pod nim jeden wynik w linii."""
    items, used, pattern = [], set(), None
    for i, line in enumerate(lines):
        new_pattern = header_pattern(line)
        if new_pattern:
            pattern = new_pattern
            used.add(i)
        elif pattern:
            used.add(i)
            match = pattern.match(line)
            items.append({k: v or "" for k, v in match.groupdict().items()}
                         if match else unrecognized(line))
    return items, used


def parse_blocks(lines):
    """Układ blokowy: nazwa / 'Wynik: .. Jednostka: ..' / 'Zakres referencyjny: ..'."""
    items, used = [], set()
    for i, line in enumerate(lines):
        match = re.match(r"^Wynik:\s*(.*?)\s*Jednostka:\s*(.*)$", line)
        if not match:
            continue
        item = {"Result": match[1], "Unit": match[2], "Parameter": "", "Reference_Range": ""}
        used.add(i)
        if i > 0 and ":" not in lines[i - 1]:
            item["Parameter"] = lines[i - 1]
            used.add(i - 1)
        if i + 1 < len(lines):
            reference = re.match(r"^Zakres referencyjny:\s*(.*)$", lines[i + 1])
            if reference:
                item["Reference_Range"] = reference[1]
                used.add(i + 1)
        items.append(item)
    for i, line in enumerate(lines):
        if i not in used and line.startswith(("Wynik:", "Zakres referencyjny:")):
            items.append(unrecognized(line))
            used.add(i)
    return items, used


def validate(item, document_problems):
    problems = list(document_problems)
    if item.get("_problem"):
        return problems + [item["_problem"]]
    names = {"Parameter": "nazwy parametru", "Result": "wyniku",
             "Unit": "jednostki", "Reference_Range": "zakresu referencyjnego"}
    for field, name in names.items():
        if not item.get(field):
            problems.append(f"Brak {name}")
    result = item.get("Result", "")
    if result in ("—", "–", "-"):
        problems.append("Brak wyniku (w dokumencie tylko myślnik)")
    elif result and not re.fullmatch(rf"(?:[<>≤≥]\s?)?{NUM}|{WORDS}", result, re.IGNORECASE):
        problems.append(f"Niejednoznaczny wynik: '{result}'")
    reference = item.get("Reference_Range", "")
    if reference and not re.fullmatch(RANGE, reference):
        problems.append("Nietypowy zapis zakresu referencyjnego")
    return problems


def make_row(item, patient_id, date, filename, problems):
    row = {column: item.get(column, "") for column in COLUMNS}
    row.update(Patient_ID=patient_id, Examination_Date=date, Source_File=filename,
               Status="REVIEW" if problems else "OK", Comment="; ".join(problems))
    return row


def process_pdf(path):
    with pdfplumber.open(path) as pdf:
        pages = [p.extract_text() or "" for p in pdf.pages]

    full_text = "\n".join(pages)
    patient_id, id_problem = find_patient_id(full_text)
    date, date_problem = find_date(full_text)
    document_problems = [p for p in (id_problem, date_problem) if p]

    output = []
    for number, text in enumerate(pages, start=1):
        lines = [clean(line) for line in text.splitlines()]
        lines = [line for line in lines if line and not is_ignored(line)]
        table_items, table_used = parse_table(lines)
        block_items, block_used = parse_blocks(lines)
        items = table_items + block_items
        used = table_used | block_used
        # Kontrola kompletności: nic nie może zniknąć bez śladu
        items += [unrecognized(line) for i, line in enumerate(lines) if i not in used]
        if not items:
            reason = "nie rozpoznano wyników" if text.strip() else "brak tekstu (możliwy skan)"
            items = [{"_problem": f"Strona {number}: {reason}"}]
        for item in items:
            problems = validate(item, document_problems)
            output.append(make_row(item, patient_id, date, path.name, problems))
    return output


def save_xlsx(rows, path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Wyniki"
    sheet.append(COLUMNS)
    for row in rows:
        sheet.append([row[column] for column in COLUMNS])
        for cell in sheet[sheet.max_row]:
            if cell.value:
                cell.data_type = "s"  # tekst, nigdy formuła
        if row["Status"] == "REVIEW":
            sheet.cell(sheet.max_row, 8).fill = PatternFill("solid", fgColor="FFF2CC")
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for letter, width in zip("ABCDEFGHI", (18, 18, 28, 14, 12, 22, 28, 10, 70)):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def main():
    parser = argparse.ArgumentParser(description="PDF z wynikami badań -> XLSX")
    parser.add_argument("--input", default="input", type=Path)
    parser.add_argument("--output", default=Path("output/wyniki.xlsx"), type=Path)
    args = parser.parse_args()

    files = sorted(p for p in args.input.glob("*") if p.suffix.lower() == ".pdf")
    if not files:
        raise SystemExit(f"Brak plików PDF w folderze: {args.input}")

    rows = []
    for path in files:
        try:
            result = process_pdf(path)
            if not result:
                result = [make_row({}, "", "", path.name, ["Dokument bez stron"])]
        except Exception as error:  # jeden uszkodzony plik nie zatrzymuje reszty
            result = [make_row({}, "", "", path.name,
                               [f"Błąd odczytu: {type(error).__name__}"])]
        rows.extend(result)
        print(f"{path.name}: {len(result)} wierszy")

    save_xlsx(rows, args.output)
    review = sum(row["Status"] == "REVIEW" for row in rows)
    print(f"Zapisano {args.output}: {len(rows)} wierszy, REVIEW: {review}")


if __name__ == "__main__":
    main()
