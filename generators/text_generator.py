"""
Generator pentru fisiere text (.txt) si Markdown (.md).

Citeste un fisier template text, gaseste placeholderele de forma {NumeCamp},
le inlocuieste cu valorile din dictionarul de date, si salveaza rezultatul.

Exemplu template:
    "Adeverinta pentru {Prenume} {Nume}, specialitatea {Specialitate}"

Dupa inlocuire cu {"Prenume": "Ion", "Nume": "Popescu", "Specialitate": "IT"}:
    "Adeverinta pentru Ion Popescu, specialitatea IT"
"""

import re


def extract_placeholders_from_text(file_path):
    """
    Gaseste toate placeholder-urile {numecamp} dintr-un fisier text.

    Cauta pattern-ul {cuvant} in continutul fisierului si returneaza
    o lista unica de nume de campuri (fara acolade).

    Args:
        file_path (str): Calea catre fisierul .txt sau .md

    Returns:
        list[str]: Lista unica de placeholder-uri gasite
            Ex: ["Prenume", "Nume", "Specialitate"]
    """
    content = _read_file_with_fallback_encoding(file_path)

    # Gasim toate {placeholder}-urile cu regex
    # Pattern: { urmat de unul sau mai multe caractere care NU sunt } sau {, apoi }
    placeholders = re.findall(r'\{([^{}]+)\}', content)

    # Returnam doar valorile unice, pastrand ordinea primei aparitii
    seen = set()
    unique = []
    for p in placeholders:
        p_stripped = p.strip()
        if p_stripped not in seen:
            seen.add(p_stripped)
            unique.append(p_stripped)

    return unique


def generate_text(template_path, data_dict, output_path):
    """
    Genereaza un fisier text inlocuind placeholder-urile cu datele din dictionar.

    Citeste template-ul, inlocuieste fiecare {cheie} cu valoarea corespunzatoare
    din data_dict, si salveaza rezultatul in output_path.

    Args:
        template_path (str): Calea catre fisierul template (.txt sau .md)
        data_dict (dict): Dictionar {placeholder: valoare}
            Ex: {"Nume": "Popescu", "Prenume": "Ion"}
        output_path (str): Calea unde se salveaza fisierul generat

    Returns:
        str: Calea fisierului generat (= output_path)
    """
    # Citim template-ul cu encoding corect
    content = _read_file_with_fallback_encoding(template_path)

    # Inlocuim fiecare {placeholder} cu valoarea din dictionar
    for key, value in data_dict.items():
        placeholder = '{' + key + '}'
        content = content.replace(placeholder, str(value))

    # Salvam rezultatul in UTF-8
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(content)

    return output_path


def _read_file_with_fallback_encoding(file_path):
    """
    Citeste un fisier text incercand mai multe encoding-uri.

    Ordinea de incercare:
    1. UTF-8 (standard modern)
    2. CP1252 (Windows romanesc, comun in documente vechi)
    3. Latin-1 (fallback universal - accepta orice byte)

    Args:
        file_path (str): Calea catre fisier

    Returns:
        str: Continutul fisierului ca string

    Raises:
        FileNotFoundError: Daca fisierul nu exista
    """
    # Lista de encoding-uri de incercat, in ordinea preferintei
    encodings = ['utf-8', 'cp1252', 'latin-1']

    for encoding in encodings:
        try:
            with open(file_path, 'r', encoding=encoding) as f:
                return f.read()
        except UnicodeDecodeError:
            # Acest encoding nu functioneaza, incercam urmatorul
            continue

    # latin-1 nu ar trebui sa dea vreodata UnicodeDecodeError,
    # dar daca totusi ajungem aici, ridicam eroare
    raise ValueError(f"Nu s-a putut citi fisierul {file_path} cu niciun encoding cunoscut")
