"""
Modul pentru citirea fisierelor Excel (.xlsx).

Extrage capetele de tabel (headers) si datele din fiecare rand,
returnand o lista de dictionare {header: valoare} folosita
de generatoarele de documente pentru inlocuirea placeholder-urilor.
"""

import openpyxl


def get_sheet_names(file_path):
    """
    Returneaza lista cu numele tuturor sheet-urilor din fisierul Excel.

    Args:
        file_path (str): Calea catre fisierul .xlsx

    Returns:
        list[str]: Lista cu numele sheet-urilor (ex: ["Sheet1", "Cursanti", "Lot2"])
    """
    workbook = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    names = workbook.sheetnames
    workbook.close()
    return names


def read_excel(file_path, sheet_name=None):
    """
    Citeste un fisier Excel si returneaza headerele si randurile ca dictionare.

    Primul rand non-gol este considerat cap de tabel (headers).
    Fiecare rand urmator devine un dictionar {header: valoare}.
    Randurile complet goale sunt ignorate.

    Args:
        file_path (str): Calea catre fisierul .xlsx
        sheet_name (str, optional): Numele sheet-ului de citit.
            Daca nu e specificat, se foloseste primul sheet.

    Returns:
        dict cu:
            - "headers" (list[str]): Capetele de tabel
            - "rows" (list[dict]): Fiecare rand ca {header: valoare}
            - "sheet_names" (list[str]): Toate sheet-urile disponibile
    """
    # Deschidem workbook-ul in modul data_only (citeste valorile, nu formulele)
    workbook = openpyxl.load_workbook(file_path, data_only=True)
    all_sheet_names = workbook.sheetnames

    # Selectam sheet-ul dorit sau primul sheet
    if sheet_name and sheet_name in all_sheet_names:
        sheet = workbook[sheet_name]
    else:
        sheet = workbook.active

    # Gasim primul rand non-gol care va fi header-ul
    headers = []
    header_row_index = None

    for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        # Verificam daca randul are cel putin o celula non-goala
        if any(cell is not None for cell in row):
            # Extragem header-urile, convertind fiecare la string
            headers = [str(cell).strip() if cell is not None else f"Coloana_{i+1}"
                       for i, cell in enumerate(row)]
            header_row_index = row_index
            break

    if not headers:
        workbook.close()
        return {"headers": [], "rows": [], "sheet_names": all_sheet_names}

    # Citim randurile de date (dupa header)
    rows = []
    for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        # Sarim peste randurile pana la si inclusiv header-ul
        if row_index <= header_row_index:
            continue

        # Sarim randurile complet goale
        if all(cell is None for cell in row):
            continue

        # Construim dictionarul {header: valoare} pentru acest rand
        row_dict = {}
        for i, header in enumerate(headers):
            # Daca randul are mai putine coloane decat header-ul, punem None
            value = row[i] if i < len(row) else None
            # Convertim la string, pastrind None ca string gol
            row_dict[header] = str(value).strip() if value is not None else ""

        rows.append(row_dict)

    workbook.close()

    return {
        "headers": headers,
        "rows": rows,
        "sheet_names": all_sheet_names
    }


def preview_data(file_path, sheet_name=None, max_rows=5):
    """
    Returneaza un preview al datelor din Excel (primele N randuri).

    Folosit in GUI pentru a arata utilizatorului ce date sunt in fisier
    inainte de a genera documentele.

    Args:
        file_path (str): Calea catre fisierul .xlsx
        sheet_name (str, optional): Sheet-ul de citit
        max_rows (int): Numarul maxim de randuri returnate (default: 5)

    Returns:
        dict cu:
            - "headers" (list[str]): Capetele de tabel
            - "rows" (list[dict]): Primele max_rows randuri
            - "total_rows" (int): Numarul total de randuri cu date
            - "sheet_names" (list[str]): Toate sheet-urile
    """
    result = read_excel(file_path, sheet_name)

    return {
        "headers": result["headers"],
        "rows": result["rows"][:max_rows],
        "total_rows": len(result["rows"]),
        "sheet_names": result["sheet_names"]
    }
