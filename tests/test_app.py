"""
Teste de integrare pentru aplicatia Flask (app.py).

Testeaza rutele API end-to-end: upload template, upload Excel,
selectie template, generare documente + descarcare ZIP.
"""

import io
import json
import zipfile
import pytest
from docx import Document
import openpyxl

from app import app


@pytest.fixture
def client():
    """
    Creeaza un client de test Flask.
    Permite trimiterea de request-uri fara a porni serverul real.
    """
    app.config['TESTING'] = True
    with app.test_client() as client:
        yield client


@pytest.fixture
def sample_docx(tmp_path):
    """Creeaza un DOCX simplu de test si returneaza bytes-ul."""
    path = tmp_path / "test.docx"
    doc = Document()
    doc.add_paragraph("Certificat pentru {Prenume} {Nume}")
    doc.add_paragraph("Specializare: {Specialitate}")
    doc.save(path)
    with open(path, 'rb') as f:
        return f.read()


@pytest.fixture
def sample_xlsx(tmp_path):
    """Creeaza un XLSX simplu de test si returneaza bytes-ul."""
    path = tmp_path / "test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Nume", "Prenume", "Specialitate"])
    ws.append(["Popescu", "Ion", "Informatica"])
    ws.append(["Ionescu", "Maria", "Matematica"])
    wb.save(path)
    with open(path, 'rb') as f:
        return f.read()


class TestIndexPage:
    """Teste pentru pagina principala."""

    def test_pagina_principala_se_incarca(self, client):
        """GET / returneaza pagina HTML."""
        resp = client.get('/')
        assert resp.status_code == 200
        assert b'AutoDocumente' in resp.data


class TestTemplateAPI:
    """Teste pentru rutele de template."""

    def test_list_templates(self, client):
        """GET /api/templates returneaza o lista (poate fi goala)."""
        resp = client.get('/api/templates')
        assert resp.status_code == 200
        data = resp.get_json()
        assert 'templates' in data
        assert isinstance(data['templates'], list)

    def test_upload_template_docx(self, client, sample_docx):
        """Upload-ul unui DOCX returneaza placeholder-urile gasite."""
        resp = client.post('/api/upload-template', data={
            'file': (io.BytesIO(sample_docx), 'test_template.docx')
        }, content_type='multipart/form-data')

        assert resp.status_code == 200
        data = resp.get_json()
        assert data['type'] == 'docx'
        assert 'Prenume' in data['placeholders']
        assert 'Nume' in data['placeholders']
        assert 'Specialitate' in data['placeholders']

    def test_upload_format_nesuportat(self, client):
        """Upload-ul unui format nesuportat returneaza eroare."""
        resp = client.post('/api/upload-template', data={
            'file': (io.BytesIO(b'content'), 'test.xyz')
        }, content_type='multipart/form-data')

        assert resp.status_code == 400
        data = resp.get_json()
        assert 'error' in data

    def test_upload_fara_fisier(self, client):
        """Request fara fisier returneaza eroare."""
        resp = client.post('/api/upload-template')
        assert resp.status_code == 400


class TestExcelAPI:
    """Teste pentru rutele Excel."""

    def test_upload_excel(self, client, sample_xlsx):
        """Upload-ul unui Excel returneaza headers + preview."""
        resp = client.post('/api/upload-excel', data={
            'file': (io.BytesIO(sample_xlsx), 'test_data.xlsx')
        }, content_type='multipart/form-data')

        assert resp.status_code == 200
        data = resp.get_json()
        assert data['headers'] == ['Nume', 'Prenume', 'Specialitate']
        assert data['total_rows'] == 2
        assert len(data['preview_rows']) == 2

    def test_upload_format_gresit(self, client):
        """Upload-ul unui non-Excel returneaza eroare."""
        resp = client.post('/api/upload-excel', data={
            'file': (io.BytesIO(b'not excel'), 'test.txt')
        }, content_type='multipart/form-data')

        assert resp.status_code == 400


class TestGenerateAPI:
    """Teste pentru generarea documentelor (end-to-end)."""

    def test_genereaza_documente_docx(self, client, sample_docx, sample_xlsx):
        """Test complet: upload template + Excel -> genereaza -> descarcare ZIP."""
        # Pas 1: Upload template
        resp1 = client.post('/api/upload-template', data={
            'file': (io.BytesIO(sample_docx), 'adeverinta.docx')
        }, content_type='multipart/form-data')
        template_data = resp1.get_json()

        # Pas 2: Upload Excel
        resp2 = client.post('/api/upload-excel', data={
            'file': (io.BytesIO(sample_xlsx), 'participanti.xlsx')
        }, content_type='multipart/form-data')
        excel_data = resp2.get_json()

        # Pas 3: Generare (mapping identic - aceleasi nume)
        resp3 = client.post('/api/generate',
            data=json.dumps({
                'template_path': template_data['path'],
                'excel_path': excel_data['path'],
                'mapping': {
                    'Nume': 'Nume',
                    'Prenume': 'Prenume',
                    'Specialitate': 'Specialitate'
                },
                'name_columns': ['Nume', 'Prenume']
            }),
            content_type='application/json'
        )

        assert resp3.status_code == 200
        assert resp3.content_type == 'application/zip'

        # Verificam ZIP-ul
        zip_data = io.BytesIO(resp3.data)
        with zipfile.ZipFile(zip_data, 'r') as zf:
            names = zf.namelist()
            assert len(names) == 2  # 2 participanti

            # Verificam ca primul document contine datele corecte
            first_doc_bytes = zf.read(names[0])
            # Salvam temporar si citim cu python-docx
            import tempfile, os
            tmp = tempfile.NamedTemporaryFile(suffix='.docx', delete=False)
            tmp.write(first_doc_bytes)
            tmp.close()

            doc = Document(tmp.name)
            all_text = '\n'.join(p.text for p in doc.paragraphs)

            # Trebuie sa contina datele din Excel (Popescu sau Ionescu)
            assert 'Popescu' in all_text or 'Ionescu' in all_text

            os.unlink(tmp.name)

    def test_genereaza_fara_template(self, client):
        """Generare fara template returneaza eroare."""
        resp = client.post('/api/generate',
            data=json.dumps({
                'template_path': '/inexistent.docx',
                'excel_path': '/inexistent.xlsx',
                'mapping': {}
            }),
            content_type='application/json'
        )
        assert resp.status_code == 400

    def test_genereaza_fara_date(self, client):
        """Generare fara body JSON returneaza eroare."""
        resp = client.post('/api/generate')
        assert resp.status_code in (400, 415)
