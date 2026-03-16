"""
Teste pentru generatorul de fisiere text/Markdown.

Verifica: extractie placeholder-uri, inlocuire corecta,
encoding, placeholder-uri lipsa, si fisiere Markdown.
"""

import os
from generators.text_generator import extract_placeholders_from_text, generate_text


class TestExtractPlaceholders:
    """Teste pentru detectia placeholder-urilor din fisiere text."""

    def test_gaseste_placeholder_uri(self, test_txt_template):
        """Verifica ca toate placeholder-urile sunt detectate."""
        placeholders = extract_placeholders_from_text(test_txt_template)
        assert "Prenume" in placeholders
        assert "Nume" in placeholders
        assert "Specialitate" in placeholders
        assert "Institutie" in placeholders

    def test_returneaza_valori_unice(self, test_txt_template):
        """Daca un placeholder apare de mai multe ori, apare o singura data in lista."""
        placeholders = extract_placeholders_from_text(test_txt_template)
        # {Nume} apare o singura data in template-ul nostru
        assert len(placeholders) == len(set(placeholders))

    def test_fisier_fara_placeholder_uri(self, tmp_path):
        """Un fisier fara {placeholder}-uri returneaza lista goala."""
        file_path = tmp_path / "no_placeholders.txt"
        file_path.write_text("Text simplu fara placeholder-uri.", encoding="utf-8")
        placeholders = extract_placeholders_from_text(str(file_path))
        assert placeholders == []

    def test_placeholder_uri_in_markdown(self, test_md_template):
        """Verifica detectia in fisiere Markdown."""
        placeholders = extract_placeholders_from_text(test_md_template)
        assert "Prenume" in placeholders
        assert "Nume" in placeholders
        assert "Specialitate" in placeholders


class TestGenerateText:
    """Teste pentru generarea fisierelor text cu date inlocuite."""

    def test_inlocuieste_placeholder_uri(self, test_txt_template, tmp_path):
        """Verifica ca {placeholder}-urile sunt inlocuite cu valorile corecte."""
        output_path = str(tmp_path / "output.txt")
        data = {
            "Prenume": "Ion",
            "Nume": "Popescu",
            "Specialitate": "Informatica",
            "Institutie": "Universitatea Bucuresti"
        }

        generate_text(test_txt_template, data, output_path)

        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()

        assert "Ion" in content
        assert "Popescu" in content
        assert "Informatica" in content
        assert "Universitatea Bucuresti" in content
        # Nu mai trebuie sa existe placeholder-uri neinlocuite
        assert "{Prenume}" not in content
        assert "{Nume}" not in content

    def test_placeholder_neexistent_in_date_ramane(self, test_txt_template, tmp_path):
        """Daca un placeholder nu are corespondent in date, ramane neschimbat."""
        output_path = str(tmp_path / "output.txt")
        data = {"Prenume": "Ion", "Nume": "Popescu"}
        # Nu dam "Specialitate" si "Institutie"

        generate_text(test_txt_template, data, output_path)

        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()

        assert "Ion" in content
        assert "Popescu" in content
        # Placeholder-urile nemapate raman
        assert "{Specialitate}" in content
        assert "{Institutie}" in content

    def test_output_este_utf8(self, test_txt_template, tmp_path):
        """Verifica ca output-ul este salvat in UTF-8."""
        output_path = str(tmp_path / "output.txt")
        data = {
            "Prenume": "Ștefan",
            "Nume": "Popescu-Târgoviște",
            "Specialitate": "Științe",
            "Institutie": "Universitatea București"
        }

        generate_text(test_txt_template, data, output_path)

        # Citim explicit ca UTF-8 - daca nu e UTF-8, va da eroare
        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()

        assert "Ștefan" in content
        assert "Popescu-Târgoviște" in content

    def test_fisierul_output_exista(self, test_txt_template, tmp_path):
        """Verifica ca fisierul output este creat pe disc."""
        output_path = str(tmp_path / "output.txt")
        data = {"Prenume": "Ion", "Nume": "Popescu",
                "Specialitate": "IT", "Institutie": "X"}

        result = generate_text(test_txt_template, data, output_path)

        assert os.path.exists(result)

    def test_generate_markdown(self, test_md_template, tmp_path):
        """Verifica ca generarea functioneaza si pentru fisiere Markdown."""
        output_path = str(tmp_path / "output.md")
        data = {
            "Prenume": "Maria",
            "Nume": "Ionescu",
            "Specialitate": "Design"
        }

        generate_text(test_md_template, data, output_path)

        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()

        assert "Maria" in content
        assert "Ionescu" in content
        assert "Design" in content
        assert "# Diploma" in content  # Markdown-ul original pastrat
