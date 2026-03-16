"""
Teste pentru generatorul PDF.

NOTA: Testarea completa a PDF-urilor cu form fields e dificila
deoarece crearea programatica de PDF-uri cu AcroForm necesita
librarii aditionale. Testam in principal detectia form fields
si erorile pentru PDF-uri fara form fields.
"""

import os
import pytest
from pypdf import PdfWriter
from generators.pdf_generator import has_form_fields, extract_form_fields, generate_pdf


def _create_simple_pdf(file_path):
    """
    Helper: Creeaza un PDF simplu FARA form fields.
    Folosit pentru a testa detectia si mesajele de eroare.
    """
    writer = PdfWriter()
    writer.add_blank_page(width=595, height=842)  # A4
    with open(file_path, 'wb') as f:
        writer.write(f)


class TestHasFormFields:
    """Teste pentru detectia campurilor de formular."""

    def test_pdf_fara_form_fields(self, tmp_path):
        """Un PDF simplu (fara form fields) returneaza False."""
        pdf_path = str(tmp_path / "simple.pdf")
        _create_simple_pdf(pdf_path)
        assert has_form_fields(pdf_path) is False

    def test_fisier_inexistent(self, tmp_path):
        """Un fisier care nu exista returneaza False (nu crash)."""
        assert has_form_fields(str(tmp_path / "inexistent.pdf")) is False


class TestExtractFormFields:
    """Teste pentru extractia numelor campurilor din PDF."""

    def test_pdf_fara_form_fields_ridica_eroare(self, tmp_path):
        """Un PDF fara form fields ridica ValueError cu mesaj clar."""
        pdf_path = str(tmp_path / "simple.pdf")
        _create_simple_pdf(pdf_path)

        with pytest.raises(ValueError, match="nu are campuri de formular"):
            extract_form_fields(pdf_path)


class TestGeneratePdf:
    """Teste pentru generarea PDF-urilor completate."""

    def test_pdf_fara_form_fields_ridica_eroare(self, tmp_path):
        """Generarea din PDF fara form fields ridica ValueError."""
        pdf_path = str(tmp_path / "simple.pdf")
        _create_simple_pdf(pdf_path)
        output_path = str(tmp_path / "output.pdf")

        with pytest.raises(ValueError, match="nu are campuri de formular"):
            generate_pdf(pdf_path, {"Nume": "Popescu"}, output_path)
