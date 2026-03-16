"""
Teste pentru modulul excel_reader.py

Verifica: citire headers, citire randuri, randuri goale,
sheet-uri multiple, preview, si cazuri limita.
"""

from excel_reader import read_excel, get_sheet_names, preview_data


class TestGetSheetNames:
    """Teste pentru functia get_sheet_names()"""

    def test_returneaza_lista_sheet_uri(self, test_excel_path):
        """Verifica ca returneaza corect numele sheet-urilor."""
        names = get_sheet_names(test_excel_path)
        assert isinstance(names, list)
        assert len(names) >= 1
        assert "Participanti" in names

    def test_multiple_sheets(self, test_excel_multiple_sheets):
        """Verifica detectia mai multor sheet-uri."""
        names = get_sheet_names(test_excel_multiple_sheets)
        assert "Lot1" in names
        assert "Lot2" in names


class TestReadExcel:
    """Teste pentru functia principala read_excel()"""

    def test_citeste_headers_corect(self, test_excel_path):
        """Verifica ca headerele sunt extrase corect din primul rand."""
        result = read_excel(test_excel_path)
        assert result["headers"] == ["Nume", "Prenume", "Specialitate"]

    def test_citeste_randuri_corect(self, test_excel_path):
        """Verifica ca datele din fiecare rand sunt citite corect ca dict-uri."""
        result = read_excel(test_excel_path)
        rows = result["rows"]

        assert len(rows) == 3
        assert rows[0]["Nume"] == "Popescu"
        assert rows[0]["Prenume"] == "Ion"
        assert rows[0]["Specialitate"] == "Informatica"

    def test_celula_goala_devine_string_gol(self, test_excel_path):
        """Verifica ca celulele goale din Excel devin string gol ''."""
        result = read_excel(test_excel_path)
        # Al treilea rand (Vasilescu) are Specialitate goala
        assert result["rows"][2]["Specialitate"] == ""

    def test_ignora_randuri_goale(self, test_excel_with_empty_rows):
        """Verifica ca randurile complet goale sunt sarite."""
        result = read_excel(test_excel_with_empty_rows)
        # Avem 2 randuri cu date, restul sunt goale
        assert len(result["rows"]) == 2
        assert result["rows"][0]["Nume"] == "Popescu"
        assert result["rows"][1]["Nume"] == "Ionescu"

    def test_selectie_sheet_specific(self, test_excel_multiple_sheets):
        """Verifica ca putem citi un sheet specific dupa nume."""
        result = read_excel(test_excel_multiple_sheets, sheet_name="Lot2")
        assert result["headers"] == ["Numele angajatului", "Functia"]
        assert len(result["rows"]) == 1
        assert result["rows"][0]["Numele angajatului"] == "Georgescu Elena"

    def test_sheet_inexistent_foloseste_default(self, test_excel_multiple_sheets):
        """Daca sheet-ul cerut nu exista, foloseste sheet-ul activ."""
        result = read_excel(test_excel_multiple_sheets, sheet_name="Inexistent")
        # Ar trebui sa cada pe sheet-ul activ (Lot1)
        assert len(result["rows"]) >= 1

    def test_returneaza_sheet_names(self, test_excel_multiple_sheets):
        """Verifica ca rezultatul include lista de sheet-uri."""
        result = read_excel(test_excel_multiple_sheets)
        assert "Lot1" in result["sheet_names"]
        assert "Lot2" in result["sheet_names"]


class TestPreviewData:
    """Teste pentru functia preview_data()"""

    def test_limiteaza_numarul_de_randuri(self, test_excel_path):
        """Verifica ca preview returneaza maxim max_rows randuri."""
        result = preview_data(test_excel_path, max_rows=2)
        assert len(result["rows"]) == 2

    def test_returneaza_total_rows(self, test_excel_path):
        """Verifica ca total_rows indica numarul real de randuri cu date."""
        result = preview_data(test_excel_path, max_rows=1)
        assert result["total_rows"] == 3  # avem 3 participanti in total

    def test_max_rows_mai_mare_decat_datele(self, test_excel_path):
        """Daca max_rows > randuri disponibile, returneaza tot ce exista."""
        result = preview_data(test_excel_path, max_rows=100)
        assert len(result["rows"]) == 3
