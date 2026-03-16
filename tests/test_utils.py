"""
Teste pentru modulul utils.py

Verifica: sanitizare filenames, construire nume output,
deduplicare, creare ZIP, detectie tip fisier.
"""

import os
import zipfile
from utils import (
    sanitize_filename,
    build_output_filename,
    deduplicate_filenames,
    create_zip,
    detect_file_type,
    ensure_dir
)


class TestSanitizeFilename:
    """Teste pentru curatarea numelor de fisiere."""

    def test_elimina_caractere_invalide(self):
        """Caracterele invalide pe Windows sunt eliminate."""
        assert sanitize_filename('test\\file/name:1') == "testfilename1"

    def test_pastreaza_diacritice(self):
        """Diacriticele romanesti sunt pastrate."""
        result = sanitize_filename("Popescu-Târgoviște")
        assert "ț" in result or "Târgoviște" in result

    def test_spatii_multiple(self):
        """Spatiile multiple devin un singur spatiu."""
        assert sanitize_filename("Ion   Popescu") == "Ion Popescu"

    def test_string_gol(self):
        """Un string gol dupa curatare devine 'document'."""
        assert sanitize_filename(":::") == "document"

    def test_lungime_maxima(self):
        """Numele e limitat la 200 caractere."""
        long_name = "a" * 300
        assert len(sanitize_filename(long_name)) == 200

    def test_puncte_la_sfarsit(self):
        """Punctele de la sfarsitul numelui sunt eliminate (problema Windows)."""
        assert sanitize_filename("document...") == "document"


class TestBuildOutputFilename:
    """Teste pentru construirea numelor fisierelor de output."""

    def test_construieste_nume_corect(self):
        """Verifica formatul: template_valoare1_valoare2.ext"""
        row = {"Nume": "Popescu", "Prenume": "Ion"}
        result = build_output_filename(
            "Adeverinta.docx", row, ["Nume", "Prenume"]
        )
        assert "Popescu" in result
        assert "Ion" in result
        assert result.endswith(".docx")

    def test_fara_coloane_de_nume(self):
        """Daca nu se specifica coloane, foloseste index-ul."""
        row = {"Nume": "Popescu"}
        result = build_output_filename("Doc.docx", row, [], index=5)
        assert "6" in result  # index 5 => numarul 6

    def test_pastreaza_extensia(self):
        """Extensia fisierului template e pastrata."""
        row = {"Nume": "X"}
        assert build_output_filename("T.pdf", row, ["Nume"]).endswith(".pdf")
        assert build_output_filename("T.txt", row, ["Nume"]).endswith(".txt")


class TestDeduplicateFilenames:
    """Teste pentru rezolvarea numelor duplicate."""

    def test_fara_duplicate(self):
        """Lista fara duplicate ramane neschimbata."""
        names = ["a.docx", "b.docx", "c.docx"]
        assert deduplicate_filenames(names) == names

    def test_cu_duplicate(self):
        """Duplicatele primesc sufix numeric."""
        names = ["doc.docx", "doc.docx", "doc.docx"]
        result = deduplicate_filenames(names)
        assert result[0] == "doc.docx"
        assert result[1] == "doc_2.docx"
        assert result[2] == "doc_3.docx"

    def test_duplicate_mixte(self):
        """Doar duplicatele sunt modificate, restul raman."""
        names = ["a.docx", "b.docx", "a.docx"]
        result = deduplicate_filenames(names)
        assert result[0] == "a.docx"
        assert result[1] == "b.docx"
        assert result[2] == "a_2.docx"


class TestCreateZip:
    """Teste pentru crearea arhivelor ZIP."""

    def test_creeaza_zip_valid(self, tmp_path):
        """Verifica ca ZIP-ul e creat si contine fisierele."""
        # Cream fisiere de test
        file1 = tmp_path / "doc1.txt"
        file2 = tmp_path / "doc2.txt"
        file1.write_text("continut 1")
        file2.write_text("continut 2")

        zip_path = str(tmp_path / "output.zip")
        create_zip([str(file1), str(file2)], zip_path)

        assert os.path.exists(zip_path)

        # Verificam continutul ZIP-ului
        with zipfile.ZipFile(zip_path, 'r') as zf:
            names = zf.namelist()
            assert "doc1.txt" in names
            assert "doc2.txt" in names

    def test_zip_contine_doar_numele_fisierelor(self, tmp_path):
        """ZIP-ul contine doar numele fisierelor, fara caile complete."""
        sub = tmp_path / "subdir"
        sub.mkdir()
        file1 = sub / "doc.txt"
        file1.write_text("test")

        zip_path = str(tmp_path / "output.zip")
        create_zip([str(file1)], zip_path)

        with zipfile.ZipFile(zip_path, 'r') as zf:
            # Trebuie sa fie doar "doc.txt", nu "subdir/doc.txt"
            assert zf.namelist() == ["doc.txt"]


class TestDetectFileType:
    """Teste pentru detectia tipului de fisier."""

    def test_docx(self):
        assert detect_file_type("template.docx") == "docx"

    def test_pdf(self):
        assert detect_file_type("diploma.pdf") == "pdf"

    def test_txt(self):
        assert detect_file_type("model.txt") == "txt"

    def test_md(self):
        assert detect_file_type("README.md") == "md"

    def test_unknown(self):
        assert detect_file_type("fisier.xyz") == "unknown"

    def test_case_insensitive(self):
        """Extensia e detectata indiferent de majuscule."""
        assert detect_file_type("DOC.DOCX") == "docx"
        assert detect_file_type("File.PDF") == "pdf"


class TestEnsureDir:
    """Teste pentru crearea directoarelor."""

    def test_creeaza_director_nou(self, tmp_path):
        """Creeaza un director care nu exista."""
        new_dir = str(tmp_path / "nou" / "sub")
        ensure_dir(new_dir)
        assert os.path.isdir(new_dir)

    def test_nu_da_eroare_daca_exista(self, tmp_path):
        """Nu da eroare daca directorul exista deja."""
        ensure_dir(str(tmp_path))  # tmp_path exista deja
        assert os.path.isdir(str(tmp_path))
