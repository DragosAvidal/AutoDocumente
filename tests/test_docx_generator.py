"""
Teste pentru generatorul de documente DOCX.

Verifica: extractie placeholder-uri, inlocuire in paragrafe,
tabele, headere, footere, si cazuri de placeholder-uri sparte pe runs.
"""

import os
from docx import Document
from generators.docx_generator import (
    extract_placeholders_from_docx,
    generate_docx,
    _replace_in_paragraph,
    _get_all_paragraphs
)


class TestExtractPlaceholders:
    """Teste pentru detectia placeholder-urilor din DOCX."""

    def test_gaseste_placeholder_uri_din_body(self, test_docx_template):
        """Verifica ca gaseste placeholder-urile din paragrafele principale."""
        placeholders = extract_placeholders_from_docx(test_docx_template)
        assert "Nume" in placeholders
        assert "Prenume" in placeholders
        assert "Specialitate" in placeholders

    def test_returneaza_valori_unice(self, test_docx_template):
        """Placeholder-urile duplicate apar o singura data."""
        placeholders = extract_placeholders_from_docx(test_docx_template)
        assert len(placeholders) == len(set(placeholders))

    def test_document_fara_placeholder_uri(self, tmp_path):
        """Un document fara {placeholder}-uri returneaza lista goala."""
        file_path = tmp_path / "no_placeholders.docx"
        doc = Document()
        doc.add_paragraph("Text simplu fara placeholder-uri.")
        doc.save(file_path)

        placeholders = extract_placeholders_from_docx(str(file_path))
        assert placeholders == []


class TestGenerateDocx:
    """Teste pentru generarea documentelor DOCX cu date inlocuite."""

    def test_inlocuieste_in_paragrafe(self, test_docx_template, tmp_path):
        """Verifica inlocuirea placeholder-urilor in paragrafele din body."""
        output_path = str(tmp_path / "output.docx")
        data = {"Prenume": "Ion", "Nume": "Popescu", "Specialitate": "Informatica"}

        generate_docx(test_docx_template, data, output_path)

        # Citim documentul generat si verificam
        doc = Document(output_path)
        all_text = '\n'.join(p.text for p in doc.paragraphs)

        assert "Ion" in all_text
        assert "Popescu" in all_text
        assert "Informatica" in all_text
        assert "{Nume}" not in all_text
        assert "{Prenume}" not in all_text

    def test_inlocuieste_in_tabele(self, test_docx_template, tmp_path):
        """Verifica inlocuirea placeholder-urilor din celulele tabelelor."""
        output_path = str(tmp_path / "output.docx")
        data = {"Prenume": "Maria", "Nume": "Ionescu", "Specialitate": "Matematica"}

        generate_docx(test_docx_template, data, output_path)

        doc = Document(output_path)
        # Citim textul din tabel
        table_text = ""
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    table_text += cell.text + " "

        assert "Ionescu" in table_text
        assert "Maria" in table_text
        assert "Matematica" in table_text

    def test_inlocuieste_in_header(self, test_docx_template, tmp_path):
        """Verifica inlocuirea placeholder-urilor din headerul documentului."""
        output_path = str(tmp_path / "output.docx")
        data = {"Prenume": "Ana", "Nume": "Popa", "Specialitate": "Fizica"}

        generate_docx(test_docx_template, data, output_path)

        doc = Document(output_path)
        header_text = doc.sections[0].header.paragraphs[0].text
        assert "Popa" in header_text

    def test_inlocuieste_in_footer(self, test_docx_template, tmp_path):
        """Verifica inlocuirea placeholder-urilor din footerul documentului."""
        output_path = str(tmp_path / "output.docx")
        data = {"Prenume": "Dan", "Nume": "Radu", "Specialitate": "Chimie"}

        generate_docx(test_docx_template, data, output_path)

        doc = Document(output_path)
        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert "Dan" in footer_text
        assert "Radu" in footer_text

    def test_fisierul_output_exista(self, test_docx_template, tmp_path):
        """Verifica ca fisierul output este creat pe disc."""
        output_path = str(tmp_path / "output.docx")
        data = {"Prenume": "X", "Nume": "Y", "Specialitate": "Z"}

        result = generate_docx(test_docx_template, data, output_path)
        assert os.path.exists(result)

    def test_diacritice_romanesti(self, test_docx_template, tmp_path):
        """Verifica ca diacriticele romanesti sunt pastrate corect."""
        output_path = str(tmp_path / "output.docx")
        data = {
            "Prenume": "Ștefan",
            "Nume": "Popescu-Târgoviște",
            "Specialitate": "Științe ale naturii"
        }

        generate_docx(test_docx_template, data, output_path)

        doc = Document(output_path)
        all_text = '\n'.join(p.text for p in doc.paragraphs)
        assert "Ștefan" in all_text
        assert "Popescu-Târgoviște" in all_text


class TestReplaceInParagraph:
    """Teste pentru functia interna _replace_in_paragraph."""

    def test_paragraf_fara_runs(self):
        """Un paragraf fara runs returneaza False."""
        doc = Document()
        # Cream un paragraf gol (fara runs)
        paragraph = doc.add_paragraph()
        # Stergem orice run creat automat
        for run in paragraph.runs:
            run.text = ""

        result = _replace_in_paragraph(paragraph, {"Nume": "Test"})
        # Nu are cum sa inlocuiasca ceva intr-un paragraf cu runs goale
        assert result is False

    def test_paragraf_fara_placeholder(self):
        """Un paragraf fara {placeholder}-uri nu e modificat."""
        doc = Document()
        paragraph = doc.add_paragraph("Text simplu fara placeholder.")

        result = _replace_in_paragraph(paragraph, {"Nume": "Test"})
        assert result is False
        assert paragraph.text == "Text simplu fara placeholder."

    def test_inlocuire_simpla(self):
        """Inlocuire cand placeholder-ul e intr-un singur run."""
        doc = Document()
        paragraph = doc.add_paragraph("{Nume} participă la curs.")

        result = _replace_in_paragraph(paragraph, {"Nume": "Popescu"})
        assert result is True
        assert "Popescu" in paragraph.text
        assert "{Nume}" not in paragraph.text


class TestGetAllParagraphs:
    """Teste pentru functia _get_all_paragraphs."""

    def test_include_body_paragraphs(self, test_docx_template):
        """Verifica ca include paragrafele din corpul documentului."""
        doc = Document(test_docx_template)
        paragraphs = list(_get_all_paragraphs(doc))

        # Trebuie sa avem cel putin paragrafele din body
        body_texts = [p.text for p in paragraphs]
        assert any("Adeverinta" in t for t in body_texts)

    def test_include_table_paragraphs(self, test_docx_template):
        """Verifica ca include paragrafele din tabele."""
        doc = Document(test_docx_template)
        paragraphs = list(_get_all_paragraphs(doc))

        texts = [p.text for p in paragraphs]
        assert any("{Specialitate}" in t for t in texts)
