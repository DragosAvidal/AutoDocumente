"""
Generator pentru fisiere PDF cu campuri de formular (AcroForm).

Functioneaza DOAR cu PDF-uri care au campuri editabile (form fields).
PDF-urile plain text (fara form fields) NU pot fi editate automat
- pentru acestea se recomanda folosirea unui template DOCX.

Campurile din formularul PDF trebuie sa aiba exact aceleasi nume
ca si coloanele din Excel (sau sa fie mapate manual in GUI).
"""

from pypdf import PdfReader, PdfWriter


def has_form_fields(file_path):
    """
    Verifica daca un PDF are campuri de formular editabile (AcroForm).

    Args:
        file_path (str): Calea catre fisierul .pdf

    Returns:
        bool: True daca PDF-ul are cel putin un camp de formular, False altfel
    """
    try:
        reader = PdfReader(file_path)
        fields = reader.get_fields()
        return fields is not None and len(fields) > 0
    except Exception:
        return False


def extract_form_fields(file_path):
    """
    Returneaza lista cu numele campurilor de formular din PDF.

    Aceste nume sunt folosite pentru maparea cu coloanele din Excel.
    De exemplu, daca PDF-ul are un camp numit "Nume", coloana Excel
    trebuie sa se numeasca tot "Nume" (sau sa fie mapata manual).

    Args:
        file_path (str): Calea catre fisierul .pdf

    Returns:
        list[str]: Lista cu numele campurilor de formular
            Ex: ["Nume", "Prenume", "Data"]

    Raises:
        ValueError: Daca PDF-ul nu are campuri de formular
    """
    reader = PdfReader(file_path)
    fields = reader.get_fields()

    if not fields:
        raise ValueError(
            "Acest PDF nu are campuri de formular editabile. "
            "Te rugam sa folosesti un template DOCX sau un PDF cu form fields."
        )

    return list(fields.keys())


def generate_pdf(template_path, data_dict, output_path):
    """
    Completeaza campurile de formular dintr-un PDF cu datele din dictionar.

    Deschide PDF-ul template, completeaza fiecare camp de formular
    cu valoarea corespunzatoare din data_dict, si salveaza un PDF nou.

    Args:
        template_path (str): Calea catre fisierul PDF template (cu form fields)
        data_dict (dict): Dictionar {nume_camp: valoare}
            Ex: {"Nume": "Popescu", "Prenume": "Ion"}
        output_path (str): Calea unde se salveaza PDF-ul completat

    Returns:
        str: Calea fisierului generat (= output_path)

    Raises:
        ValueError: Daca PDF-ul nu are campuri de formular
    """
    reader = PdfReader(template_path)

    # Verificam ca PDF-ul are form fields
    if not reader.get_fields():
        raise ValueError(
            "Acest PDF nu are campuri de formular editabile. "
            "Te rugam sa folosesti un template DOCX sau un PDF cu form fields."
        )

    writer = PdfWriter()

    # Copiem toate paginile din template in writer
    writer.append(reader)

    # Completam campurile de formular cu datele din dictionar
    # update_page_form_field_values actualizeaza campurile pe fiecare pagina
    for page_num in range(len(writer.pages)):
        writer.update_page_form_field_values(
            writer.pages[page_num],
            data_dict
        )

    # Salvam PDF-ul completat
    with open(output_path, 'wb') as f:
        writer.write(f)

    return output_path
