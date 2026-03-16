"""
Fixtures pytest partajate intre toate testele.

Creeaza fisiere temporare de test (Excel, DOCX, TXT) pe care
generatoarele le folosesc in teste, apoi le sterge automat dupa test.
"""

import os
import pytest
import openpyxl
from docx import Document


@pytest.fixture
def tmp_dir(tmp_path):
    """
    Returneaza un director temporar creat automat de pytest.
    Se sterge automat dupa fiecare test.
    """
    return tmp_path


@pytest.fixture
def test_excel_path(tmp_path):
    """
    Creeaza un fisier Excel de test cu 3 participanti.

    Structura:
        | Nume     | Prenume  | Specialitate |
        |----------|----------|--------------|
        | Popescu  | Ion      | Informatica  |
        | Ionescu  | Maria    | Matematica   |
        | Vasilescu| Andrei   |              |  <- celula goala intentionat
    """
    file_path = tmp_path / "test_data.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Participanti"

    # Header
    ws.append(["Nume", "Prenume", "Specialitate"])
    # Date
    ws.append(["Popescu", "Ion", "Informatica"])
    ws.append(["Ionescu", "Maria", "Matematica"])
    ws.append(["Vasilescu", "Andrei", None])  # celula goala

    wb.save(file_path)
    return str(file_path)


@pytest.fixture
def test_excel_multiple_sheets(tmp_path):
    """
    Creeaza un Excel cu doua sheet-uri pentru a testa selectia de sheet.

    Sheet "Lot1": 2 persoane
    Sheet "Lot2": 1 persoana cu coloane diferite
    """
    file_path = tmp_path / "multi_sheet.xlsx"
    wb = openpyxl.Workbook()

    # Sheet 1
    ws1 = wb.active
    ws1.title = "Lot1"
    ws1.append(["Nume", "Prenume"])
    ws1.append(["Popa", "Ana"])
    ws1.append(["Radu", "Dan"])

    # Sheet 2
    ws2 = wb.create_sheet("Lot2")
    ws2.append(["Numele angajatului", "Functia"])
    ws2.append(["Georgescu Elena", "Inginer"])

    wb.save(file_path)
    return str(file_path)


@pytest.fixture
def test_excel_with_empty_rows(tmp_path):
    """
    Creeaza un Excel care are randuri goale intercalate.
    Testam ca generatorul le ignora corect.
    """
    file_path = tmp_path / "empty_rows.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active

    ws.append(["Nume", "Prenume"])
    ws.append(["Popescu", "Ion"])
    ws.append([None, None])  # rand gol
    ws.append(["Ionescu", "Maria"])
    ws.append([None, None])  # rand gol la final

    wb.save(file_path)
    return str(file_path)


@pytest.fixture
def test_docx_template(tmp_path):
    """
    Creeaza un document DOCX de test cu placeholder-uri in:
    - paragraf normal
    - tabel
    - header
    - footer

    Continut: "Adeverinta pentru {Prenume} {Nume}, specialitatea {Specialitate}"
    """
    file_path = tmp_path / "test_template.docx"
    doc = Document()

    # Paragraf cu placeholder-uri
    doc.add_paragraph("Adeverinta de participare")
    doc.add_paragraph("Prin prezenta se adevereste ca {Prenume} {Nume} "
                      "a participat la cursul de formare.")
    doc.add_paragraph("Specialitatea: {Specialitate}")

    # Tabel cu placeholder-uri
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Nume"
    table.cell(0, 1).text = "Specialitate"
    table.cell(1, 0).text = "{Nume} {Prenume}"
    table.cell(1, 1).text = "{Specialitate}"

    # Header si footer cu placeholder-uri
    section = doc.sections[0]
    header_para = section.header.paragraphs[0]
    header_para.text = "Document pentru {Nume}"
    footer_para = section.footer.paragraphs[0]
    footer_para.text = "Emis pentru {Prenume} {Nume}"

    doc.save(file_path)
    return str(file_path)


@pytest.fixture
def test_txt_template(tmp_path):
    """
    Creeaza un fisier text de test cu placeholder-uri.
    """
    file_path = tmp_path / "test_template.txt"
    content = """Adeverinta de participare

Prin prezenta se adevereste ca {Prenume} {Nume}
a participat la cursul de formare profesionala.

Specialitatea: {Specialitate}
Institutia: {Institutie}
"""
    file_path.write_text(content, encoding="utf-8")
    return str(file_path)


@pytest.fixture
def test_md_template(tmp_path):
    """
    Creeaza un fisier Markdown de test cu placeholder-uri.
    """
    file_path = tmp_path / "test_template.md"
    content = """# Diploma

**Participant:** {Prenume} {Nume}
**Specializare:** {Specialitate}
"""
    file_path.write_text(content, encoding="utf-8")
    return str(file_path)
