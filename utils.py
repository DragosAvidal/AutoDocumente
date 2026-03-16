"""
Functii utilitare pentru AutoDocumente.

Contine: sanitizare nume de fisiere, constructie nume output,
creare arhive ZIP, detectie tip fisier, si gestionare directoare.
Toate functiile sunt cross-platform (Windows + macOS).
"""

import os
import re
import sys
import zipfile


def sanitize_filename(name):
    """
    Curata un string pentru a fi folosit ca nume de fisier valid.

    Elimina caracterele invalide pe Windows (cele mai restrictive):
    \\ / : * ? " < > |
    Inlocuieste spatiile multiple cu un singur spatiu.
    Limiteaza lungimea la 200 caractere.

    Diacriticele romanesti (ă, â, î, ș, ț) sunt PASTRATE
    deoarece sunt suportate de NTFS (Windows) si APFS/HFS+ (macOS).

    Args:
        name (str): Stringul de curatat

    Returns:
        str: Nume de fisier valid
            Ex: "Popescu Ion - Informatica" din "Popescu/Ion: Informatica"
    """
    # Eliminam caracterele invalide pe Windows
    name = re.sub(r'[\\/:*?"<>|]', '', name)

    # Inlocuim spatiile multiple cu un singur spatiu
    name = re.sub(r'\s+', ' ', name)

    # Eliminam spatiile de la inceput si sfarsit
    name = name.strip()

    # Eliminam punctele de la sfarsitul numelui (problema Windows)
    name = name.rstrip('.')

    # Limita lungime (fara extensie)
    if len(name) > 200:
        name = name[:200]

    # Daca dupa curatare a ramas string gol, punem un fallback
    if not name:
        name = "document"

    return name


def build_output_filename(template_name, row_data, name_columns, index=0):
    """
    Construieste numele fisierului de output pentru un participant.

    Formatul: {NumeTemplate}_{Valoare1}_{Valoare2}.{extensie}

    Daca exista duplicate (ex: doi "Popescu Ion"), adauga sufix _2, _3 etc.

    Args:
        template_name (str): Numele fisierului template original
            Ex: "Adeverinta_participare.docx"
        row_data (dict): Datele participantului {header: valoare}
        name_columns (list[str]): Coloanele folosite in numele fisierului
            Ex: ["Nume", "Prenume"]
        index (int): Index-ul participantului (pentru evitarea duplicatelor)

    Returns:
        str: Numele fisierului de output (cu extensie)
            Ex: "Adeverinta_participare_Popescu_Ion.docx"
    """
    # Extragem extensia din template
    base_name, ext = os.path.splitext(template_name)

    # Construim sufixul din coloanele selectate
    suffix_parts = []
    for col in name_columns:
        value = row_data.get(col, "")
        if value:
            suffix_parts.append(str(value))

    # Daca nu avem coloane de nume, folosim index-ul
    if suffix_parts:
        suffix = "_".join(suffix_parts)
    else:
        suffix = str(index + 1)

    # Compunem numele final
    full_name = f"{base_name}_{suffix}{ext}"

    # Sanitizam
    # Pastram extensia separata pentru sanitizare
    sanitized = sanitize_filename(f"{base_name}_{suffix}") + ext

    return sanitized


def deduplicate_filenames(filenames):
    """
    Adauga sufixe numerice la numele de fisiere duplicate.

    Daca lista contine "Adeverinta_Popescu.docx" de doua ori,
    al doilea devine "Adeverinta_Popescu_2.docx".

    Args:
        filenames (list[str]): Lista de nume de fisiere

    Returns:
        list[str]: Lista cu duplicatele rezolvate
    """
    seen = {}
    result = []

    for name in filenames:
        if name not in seen:
            seen[name] = 1
            result.append(name)
        else:
            seen[name] += 1
            base, ext = os.path.splitext(name)
            result.append(f"{base}_{seen[name]}{ext}")

    return result


def create_zip(file_paths, zip_path):
    """
    Impacheteaza o lista de fisiere intr-o arhiva ZIP.

    Fisierele sunt adaugate in ZIP doar cu numele lor (fara calea completa),
    pentru ca la dezarhivare sa fie direct in folderul curent.

    Args:
        file_paths (list[str]): Lista de cai catre fisierele de inclus
        zip_path (str): Calea unde se salveaza arhiva ZIP

    Returns:
        str: Calea arhivei create (= zip_path)
    """
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for file_path in file_paths:
            # Adaugam doar numele fisierului, nu toata calea
            arcname = os.path.basename(file_path)
            zf.write(file_path, arcname)

    return zip_path


def get_app_dir():
    """
    Returneaza directorul de baza al aplicatiei.

    CROSS-PLATFORM: Functioneaza diferit in functie de context:
    - Executabil PyInstaller: directorul unde se afla .exe/.app
    - Script Python normal: directorul unde se afla scriptul

    Returns:
        str: Calea absoluta catre directorul aplicatiei
    """
    # Daca suntem in executabil PyInstaller
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    # Daca suntem in script Python normal
    return os.path.dirname(os.path.abspath(__file__))


def get_output_dir():
    """
    Returneaza calea catre directorul Output/ si il creeaza daca nu exista.

    Output/ este intotdeauna langa executabil/script, nu in directorul curent.

    Returns:
        str: Calea absoluta catre directorul Output/
    """
    output_dir = os.path.join(get_app_dir(), "Output")
    ensure_dir(output_dir)
    return output_dir


def get_modele_dir():
    """
    Returneaza calea catre directorul Modele/ (template-uri).

    Returns:
        str: Calea absoluta catre directorul Modele/
    """
    return os.path.join(get_app_dir(), "Modele")


def ensure_dir(path):
    """
    Creeaza un director daca nu exista.

    Creeaza si directoarele parinte daca e necesar (echivalent mkdir -p).

    Args:
        path (str): Calea directorului de creat
    """
    os.makedirs(path, exist_ok=True)


def detect_file_type(file_path):
    """
    Detecteaza tipul unui fisier dupa extensie.

    Args:
        file_path (str): Calea sau numele fisierului

    Returns:
        str: Tipul fisierului - "docx", "pdf", "txt", "md", sau "unknown"
    """
    ext = os.path.splitext(file_path)[1].lower()

    type_map = {
        '.docx': 'docx',
        '.pdf': 'pdf',
        '.txt': 'txt',
        '.md': 'md',
    }

    return type_map.get(ext, 'unknown')
