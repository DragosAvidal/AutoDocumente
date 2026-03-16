"""
AutoDocumente - Aplicatia principala Flask.

Server web local care ofera o interfata grafica (GUI) in browser
pentru generarea automata de documente din template-uri + date Excel.

Rute API:
    GET  /                  - Pagina principala (GUI)
    GET  /api/templates     - Lista template-urilor din Modele/
    POST /api/upload-template - Upload template, returneaza placeholder-uri
    POST /api/upload-excel  - Upload Excel, returneaza headers + preview
    POST /api/generate      - Genereaza documentele, returneaza ZIP
"""

import os
import sys
import json
import tempfile
import webbrowser
import threading
from flask import Flask, render_template, request, jsonify, send_file

from excel_reader import read_excel, preview_data, get_sheet_names
from generators.text_generator import extract_placeholders_from_text, generate_text
from generators.docx_generator import extract_placeholders_from_docx, generate_docx
from generators.pdf_generator import extract_form_fields, has_form_fields, generate_pdf
from utils import (
    detect_file_type, sanitize_filename, build_output_filename,
    deduplicate_filenames, create_zip, get_output_dir, get_modele_dir,
    ensure_dir, get_app_dir
)


# Configuram Flask sa gaseasca template-urile si fisierele statice
# relativ la directorul aplicatiei (important pentru PyInstaller)
app = Flask(
    __name__,
    template_folder=os.path.join(get_app_dir(), 'templates'),
    static_folder=os.path.join(get_app_dir(), 'static')
)

# Limita maxima pentru upload: 50MB (suficient pentru DOCX-uri mari)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

# Director temporar pentru fisierele uploadate in sesiunea curenta
UPLOAD_DIR = os.path.join(tempfile.gettempdir(), 'autodocumente_uploads')
ensure_dir(UPLOAD_DIR)


# ============================================================================
# RUTE PAGINA
# ============================================================================

@app.route('/')
def index():
    """
    Serveste pagina principala a aplicatiei (GUI).
    Este un single-page HTML cu toate cele 4 sectiuni.
    """
    return render_template('index.html')


# ============================================================================
# API: TEMPLATE-URI
# ============================================================================

@app.route('/api/templates', methods=['GET'])
def list_templates():
    """
    Returneaza lista fisierelor template din directorul Modele/.

    Raspuns JSON:
        {
            "templates": [
                {"name": "Adeverinta LOT1.docx", "type": "docx"},
                {"name": "Diploma.pdf", "type": "pdf"}
            ]
        }
    """
    modele_dir = get_modele_dir()
    templates = []

    if os.path.exists(modele_dir):
        for filename in sorted(os.listdir(modele_dir)):
            file_type = detect_file_type(filename)
            # Includem doar formatele suportate
            if file_type in ('docx', 'pdf', 'txt', 'md'):
                templates.append({
                    "name": filename,
                    "type": file_type
                })

    return jsonify({"templates": templates})


@app.route('/api/upload-template', methods=['POST'])
def upload_template():
    """
    Primeste un fisier template uploadat si extrage placeholder-urile.

    Salveaza fisierul temporar si returneaza lista de placeholder-uri
    gasite in document ({Nume}, {Prenume}, etc.)

    Raspuns JSON:
        {
            "filename": "Adeverinta.docx",
            "type": "docx",
            "placeholders": ["Nume", "Prenume", "Specialitate"],
            "path": "/tmp/autodocumente_uploads/Adeverinta.docx"
        }
    """
    if 'file' not in request.files:
        return jsonify({"error": "Nu s-a trimis niciun fisier."}), 400

    file = request.files['file']
    if not file.filename:
        return jsonify({"error": "Numele fisierului este gol."}), 400

    file_type = detect_file_type(file.filename)
    if file_type == 'unknown':
        return jsonify({"error": "Format nesuportat. Foloseste DOCX, PDF, TXT sau MD."}), 400

    # Salvam fisierul temporar
    safe_name = sanitize_filename(os.path.splitext(file.filename)[0])
    ext = os.path.splitext(file.filename)[1]
    save_path = os.path.join(UPLOAD_DIR, safe_name + ext)
    file.save(save_path)

    # Extragem placeholder-urile in functie de tipul fisierului
    try:
        placeholders = _extract_placeholders(save_path, file_type)
    except Exception as e:
        return jsonify({"error": f"Eroare la citirea template-ului: {str(e)}"}), 400

    return jsonify({
        "filename": file.filename,
        "type": file_type,
        "placeholders": placeholders,
        "path": save_path
    })


@app.route('/api/select-template', methods=['POST'])
def select_template():
    """
    Selecteaza un template existent din directorul Modele/.

    Primeste numele fisierului si returneaza placeholder-urile gasite.

    Body JSON:
        {"filename": "Adeverinta LOT1.docx"}

    Raspuns JSON:
        {
            "filename": "Adeverinta LOT1.docx",
            "type": "docx",
            "placeholders": ["Nume", "Prenume"],
            "path": "C:/path/to/Modele/Adeverinta LOT1.docx"
        }
    """
    data = request.get_json()
    if not data or 'filename' not in data:
        return jsonify({"error": "Lipseste numele fisierului."}), 400

    filename = data['filename']
    file_path = os.path.join(get_modele_dir(), filename)

    if not os.path.exists(file_path):
        return jsonify({"error": f"Fisierul '{filename}' nu exista in Modele/."}), 404

    file_type = detect_file_type(filename)

    try:
        placeholders = _extract_placeholders(file_path, file_type)
    except Exception as e:
        return jsonify({"error": f"Eroare la citirea template-ului: {str(e)}"}), 400

    return jsonify({
        "filename": filename,
        "type": file_type,
        "placeholders": placeholders,
        "path": file_path
    })


# ============================================================================
# API: EXCEL
# ============================================================================

@app.route('/api/upload-excel', methods=['POST'])
def upload_excel():
    """
    Primeste un fisier Excel uploadat si returneaza headerele + preview.

    Raspuns JSON:
        {
            "filename": "Lista_cursanti.xlsx",
            "headers": ["Nume", "Prenume", "Specialitate"],
            "preview_rows": [{"Nume": "Popescu", ...}, ...],
            "total_rows": 64,
            "sheet_names": ["Sheet1", "Lot2"],
            "path": "/tmp/.../Lista_cursanti.xlsx"
        }
    """
    if 'file' not in request.files:
        return jsonify({"error": "Nu s-a trimis niciun fisier."}), 400

    file = request.files['file']
    if not file.filename:
        return jsonify({"error": "Numele fisierului este gol."}), 400

    if not file.filename.lower().endswith(('.xlsx', '.xls')):
        return jsonify({"error": "Fisierul trebuie sa fie .xlsx sau .xls"}), 400

    # Salvam fisierul temporar
    safe_name = sanitize_filename(os.path.splitext(file.filename)[0])
    save_path = os.path.join(UPLOAD_DIR, safe_name + '.xlsx')
    file.save(save_path)

    # Citim sheet-ul specificat (sau default)
    sheet_name = request.form.get('sheet_name', None)

    try:
        preview = preview_data(save_path, sheet_name=sheet_name, max_rows=5)
    except Exception as e:
        return jsonify({"error": f"Eroare la citirea Excel: {str(e)}"}), 400

    return jsonify({
        "filename": file.filename,
        "headers": preview["headers"],
        "preview_rows": preview["rows"],
        "total_rows": preview["total_rows"],
        "sheet_names": preview["sheet_names"],
        "path": save_path
    })


@app.route('/api/excel-sheet', methods=['POST'])
def change_excel_sheet():
    """
    Schimba sheet-ul selectat dintr-un Excel deja uploadat.

    Body JSON:
        {"path": "/tmp/.../file.xlsx", "sheet_name": "Lot2"}
    """
    data = request.get_json()
    if not data or 'path' not in data:
        return jsonify({"error": "Lipseste calea fisierului."}), 400

    file_path = data['path']
    sheet_name = data.get('sheet_name')

    try:
        preview = preview_data(file_path, sheet_name=sheet_name, max_rows=5)
    except Exception as e:
        return jsonify({"error": f"Eroare la citirea Excel: {str(e)}"}), 400

    return jsonify({
        "headers": preview["headers"],
        "preview_rows": preview["rows"],
        "total_rows": preview["total_rows"],
        "sheet_names": preview["sheet_names"]
    })


# ============================================================================
# API: GENERARE DOCUMENTE
# ============================================================================

@app.route('/api/generate', methods=['POST'])
def generate_documents():
    """
    Genereaza toate documentele si returneaza un ZIP cu ele.

    Body JSON:
        {
            "template_path": "/path/to/template.docx",
            "excel_path": "/path/to/data.xlsx",
            "sheet_name": "Sheet1",          (optional)
            "mapping": {"Nume": "Numele angajatului", ...},
            "name_columns": ["Nume", "Prenume"]
        }

    mapping: {placeholder_din_template: coloana_din_excel}
    name_columns: coloanele folosite pt numele fisierelor de output

    Returneaza: fisier ZIP cu toate documentele generate.
    """
    data = request.get_json()

    # Validari
    if not data:
        return jsonify({"error": "Nu s-au trimis date."}), 400

    template_path = data.get('template_path')
    excel_path = data.get('excel_path')
    mapping = data.get('mapping', {})
    name_columns = data.get('name_columns', [])
    sheet_name = data.get('sheet_name')

    if not template_path or not os.path.exists(template_path):
        return jsonify({"error": "Template-ul nu a fost gasit."}), 400
    if not excel_path or not os.path.exists(excel_path):
        return jsonify({"error": "Fisierul Excel nu a fost gasit."}), 400

    # Citim datele din Excel
    try:
        excel_data = read_excel(excel_path, sheet_name=sheet_name)
    except Exception as e:
        return jsonify({"error": f"Eroare la citirea Excel: {str(e)}"}), 400

    if not excel_data["rows"]:
        return jsonify({"error": "Fisierul Excel nu contine date (doar header)."}), 400

    # Detectam tipul template-ului
    file_type = detect_file_type(template_path)
    template_name = os.path.basename(template_path)

    # Directorul temporar pentru fisierele generate
    output_temp = tempfile.mkdtemp(prefix='autodocumente_output_')

    # Construim numele fisierelor si le deduplicam
    filenames = []
    for i, row in enumerate(excel_data["rows"]):
        # Construim dict-ul de date aplicand mapping-ul
        # mapping: {placeholder_template: coloana_excel}
        mapped_data = _apply_mapping(row, mapping)
        fname = build_output_filename(template_name, mapped_data, name_columns, index=i)
        filenames.append(fname)

    filenames = deduplicate_filenames(filenames)

    # Generam fiecare document
    generated_files = []
    errors = []

    for i, row in enumerate(excel_data["rows"]):
        output_path = os.path.join(output_temp, filenames[i])
        mapped_data = _apply_mapping(row, mapping)

        try:
            if file_type == 'docx':
                generate_docx(template_path, mapped_data, output_path)
            elif file_type in ('txt', 'md'):
                generate_text(template_path, mapped_data, output_path)
            elif file_type == 'pdf':
                generate_pdf(template_path, mapped_data, output_path)
            else:
                errors.append(f"Rand {i+1}: format nesuportat '{file_type}'")
                continue

            generated_files.append(output_path)

        except Exception as e:
            errors.append(f"Rand {i+1} ({filenames[i]}): {str(e)}")

    if not generated_files:
        return jsonify({
            "error": "Nu s-a generat niciun document.",
            "details": errors
        }), 400

    # Copiem si in Output/ (permanent)
    output_dir = get_output_dir()
    permanent_files = []
    for fp in generated_files:
        dest = os.path.join(output_dir, os.path.basename(fp))
        import shutil
        shutil.copy2(fp, dest)
        permanent_files.append(dest)

    # Cream ZIP-ul
    zip_path = os.path.join(output_temp, 'documente_generate.zip')
    create_zip(generated_files, zip_path)

    return send_file(
        zip_path,
        mimetype='application/zip',
        as_attachment=True,
        download_name='documente_generate.zip'
    )


# ============================================================================
# FUNCTII HELPER
# ============================================================================

def _extract_placeholders(file_path, file_type):
    """
    Extrage placeholder-urile din orice tip de fisier suportat.

    Args:
        file_path (str): Calea catre fisier
        file_type (str): Tipul fisierului ("docx", "pdf", "txt", "md")

    Returns:
        list[str]: Lista de placeholder-uri gasite
    """
    if file_type == 'docx':
        return extract_placeholders_from_docx(file_path)
    elif file_type in ('txt', 'md'):
        return extract_placeholders_from_text(file_path)
    elif file_type == 'pdf':
        if has_form_fields(file_path):
            return extract_form_fields(file_path)
        else:
            return []
    return []


def _apply_mapping(row_data, mapping):
    """
    Transforma datele din Excel aplicand mapping-ul placeholder -> coloana.

    Daca mapping-ul e gol, presupune ca placeholder-urile au
    aceleasi nume ca si coloanele din Excel (identitate).

    Args:
        row_data (dict): Datele unui rand din Excel {coloana: valoare}
        mapping (dict): {placeholder_template: coloana_excel}

    Returns:
        dict: {placeholder: valoare} gata de inlocuire
    """
    if not mapping:
        # Fara mapping explicit = se folosesc coloanele Excel direct
        return row_data

    # Aplicam mapping-ul: placeholder -> valoare din coloana Excel
    result = {}
    for placeholder, excel_column in mapping.items():
        result[placeholder] = row_data.get(excel_column, "")

    return result


# ============================================================================
# PORNIRE APLICATIE
# ============================================================================

def open_browser():
    """
    Deschide browserul la adresa aplicatiei dupa un mic delay.
    Ruleaza intr-un thread separat pentru a nu bloca Flask.
    """
    import time
    time.sleep(1.5)  # Asteptam ca Flask sa porneasca
    webbrowser.open('http://localhost:5000')


if __name__ == '__main__':
    # Deschidem browserul automat (intr-un thread separat)
    threading.Thread(target=open_browser, daemon=True).start()

    print("=" * 50)
    print("  AutoDocumente - Generator de documente")
    print("  Deschide http://localhost:5000 in browser")
    print("  Apasa Ctrl+C pentru a opri")
    print("=" * 50)

    app.run(host='127.0.0.1', port=5000, debug=False)
