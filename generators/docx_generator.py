"""
Generator pentru fisiere Word (.docx).

Deschide un document DOCX template, gaseste placeholder-urile de forma {NumeCamp}
in paragrafe, tabele, headere si footere, le inlocuieste cu valorile din dictionar,
si salveaza un document nou.

PROBLEMA IMPORTANTA: python-docx stocheaza textul in "runs" (fragmente cu formatare
diferita). Un placeholder {Nume} poate fi spart in mai multe runs:
  Run 1: "{Nu"  Run 2: "me}"
Algoritmul nostru concateneaza toate run-urile, face inlocuirea pe textul complet,
apoi pune rezultatul in primul run si goleste restul.
"""

import re
import copy
from docx import Document


def extract_placeholders_from_docx(file_path):
    """
    Gaseste toate placeholder-urile {numecamp} dintr-un document DOCX.

    Scaneza toate locatiile posibile din document: paragrafe body,
    celule de tabel, headere si footere din fiecare sectiune.

    Args:
        file_path (str): Calea catre fisierul .docx

    Returns:
        list[str]: Lista unica de placeholder-uri gasite (fara acolade)
            Ex: ["Prenume", "Nume", "Specialitate"]
    """
    doc = Document(file_path)
    all_text = ""

    # Colectam tot textul din document intr-un singur string
    for paragraph in _get_all_paragraphs(doc):
        # Concatenam run-urile pentru a gasi placeholder-urile chiar daca
        # sunt sparte pe mai multe runs
        full_text = ''.join(run.text for run in paragraph.runs)
        all_text += full_text + "\n"

    # Gasim placeholder-urile cu regex
    placeholders = re.findall(r'\{([^{}]+)\}', all_text)

    # Returnam doar valorile unice, pastrand ordinea
    seen = set()
    unique = []
    for p in placeholders:
        p_stripped = p.strip()
        if p_stripped not in seen:
            seen.add(p_stripped)
            unique.append(p_stripped)

    return unique


def generate_docx(template_path, data_dict, output_path):
    """
    Genereaza un document DOCX inlocuind placeholder-urile cu date.

    Deschide template-ul, parcurge FIECARE paragraf (inclusiv din tabele,
    headere, footere) si inlocuieste {cheie} cu valoarea din data_dict.

    Args:
        template_path (str): Calea catre fisierul template .docx
        data_dict (dict): Dictionar {placeholder: valoare}
            Ex: {"Nume": "Popescu", "Prenume": "Ion"}
        output_path (str): Calea unde se salveaza documentul generat

    Returns:
        str: Calea fisierului generat (= output_path)
    """
    doc = Document(template_path)

    # Parcurgem toate paragrafele din document si inlocuim
    for paragraph in _get_all_paragraphs(doc):
        _replace_in_paragraph(paragraph, data_dict)

    doc.save(output_path)
    return output_path


def _get_all_paragraphs(doc):
    """
    Generator care returneaza FIECARE paragraf din document.

    Un document DOCX are paragrafe ascunse in mai multe locuri:
    1. Corpul documentului (doc.paragraphs)
    2. Celulele din tabele (inclusiv tabele nested in alte tabele)
    3. Headerele fiecarei sectiuni
    4. Footerele fiecarei sectiuni

    Aceasta functie le parcurge pe TOATE.

    Args:
        doc: Obiect Document din python-docx

    Yields:
        Paragraph: Fiecare paragraf din document
    """
    # 1. Paragrafele din corpul documentului
    for paragraph in doc.paragraphs:
        yield paragraph

    # 2. Paragrafele din celulele tabelelor
    for table in doc.tables:
        yield from _get_paragraphs_from_table(table)

    # 3. Paragrafele din headere si footere
    for section in doc.sections:
        # Header
        for paragraph in section.header.paragraphs:
            yield paragraph
        # Footer
        for paragraph in section.footer.paragraphs:
            yield paragraph


def _get_paragraphs_from_table(table):
    """
    Extrage recursiv paragrafele din tabel (inclusiv tabele nested).

    Un tabel poate contine celule care la randul lor contin alte tabele.
    Aceasta functie le parcurge recursiv.

    Args:
        table: Obiect Table din python-docx

    Yields:
        Paragraph: Fiecare paragraf din fiecare celula a tabelului
    """
    for row in table.rows:
        for cell in row.cells:
            # Paragrafele din celula
            for paragraph in cell.paragraphs:
                yield paragraph
            # Tabele nested in celula (recursiv)
            for nested_table in cell.tables:
                yield from _get_paragraphs_from_table(nested_table)


def _replace_in_paragraph(paragraph, replacements):
    """
    Inlocuieste {placeholder}-urile dintr-un paragraf DOCX.

    ALGORITMUL (rezolva problema runs sparte):
    1. Concateneaza textul tuturor run-urilor intr-un singur string
    2. Verifica daca exista vreun {placeholder} de inlocuit
    3. Face inlocuirea pe stringul complet
    4. Pune rezultatul in PRIMUL run (pastreaza formatarea acestuia)
    5. Goleste textul celorlalte runs (pastreaza obiectele XML intacte)

    NOTA: Formatarea primului run (font, size, bold etc.) se aplica
    pe tot textul inlocuit. Daca placeholder-ul avea formatari mixte,
    se pierd - dar aceasta este o compromis acceptabil.

    Args:
        paragraph: Obiect Paragraph din python-docx
        replacements (dict): {placeholder: valoare}

    Returns:
        bool: True daca s-a facut cel putin o inlocuire, False altfel
    """
    # Daca paragraful nu are runs, nu avem ce inlocui
    if not paragraph.runs:
        return False

    # Pas 1: Concatenam tot textul
    full_text = ''.join(run.text for run in paragraph.runs)

    # Pas 2: Verificam rapid daca exista vreun placeholder
    if '{' not in full_text:
        return False

    # Pas 3: Inlocuim fiecare {placeholder} cu valoarea
    changed = False
    for key, value in replacements.items():
        placeholder = '{' + key + '}'
        if placeholder in full_text:
            full_text = full_text.replace(placeholder, str(value))
            changed = True

    if not changed:
        return False

    # Pas 4: Punem textul rezultat in primul run
    paragraph.runs[0].text = full_text

    # Pas 5: Golim celelalte runs
    for run in paragraph.runs[1:]:
        run.text = ''

    return True
