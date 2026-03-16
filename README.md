# AutoDocumente

Generator automat de documente (diplome, adeverinte, certificate) din template-uri + Excel.

Ai un model de document cu campuri de completat si o lista de participanti in Excel?
AutoDocumente genereaza automat cate un document personalizat pentru fiecare participant.

---

## Cum descarci (utilizatori non-tehnici)

1. Mergi la pagina **Releases**: https://github.com/DragosAvidal/AutoDocumente/releases
2. Descarca fisierul potrivit:
   - **Windows**: `AutoDocumente.exe`
   - **macOS**: `AutoDocumente-macOS.zip` (dezarhiveaza dupa descarcare)
3. Pune executabilul intr-un folder nou (de exemplu: `C:\AutoDocumente\`)
4. Creeaza un folder `Modele` in acelasi loc si pune template-urile acolo
5. Dublu-click pe `AutoDocumente.exe` - se deschide automat in browser

**NOTA Windows:** La prima rulare, Windows poate afisa un avertisment "Windows protected your PC". Click "More info" -> "Run anyway". Aplicatia este sigura.

---

## Cum pregatesti template-ul

Template-ul este documentul model (DOCX, TXT sau MD) in care pui **placeholder-uri** acolo unde vrei sa fie completate datele.

### Placeholder-uri

Un placeholder arata asa: `{NumeCamp}`

Exemple:
- `{Nume}` - va fi inlocuit cu numele participantului
- `{Prenume}` - va fi inlocuit cu prenumele
- `{Specialitate}` - va fi inlocuit cu specialitatea
- `{Numele Institutiei}` - va fi inlocuit cu numele institutiei

### Exemplu de template (DOCX)

```
ADEVERINTA DE PARTICIPARE

Prin prezenta se adevereste ca {Prenume} {Nume},
avand specialitatea {Specialitate}, a participat la cursul
de formare profesionala organizat de {Numele Institutiei}.
```

### Reguli importante

- Placeholder-urile trebuie sa fie **exact** intre acolade: `{NumeExact}`
- Numele din placeholder trebuie sa fie **identic** cu capul de tabel din Excel
- Poti pune placeholder-uri oriunde: in text, in tabele, in header, in footer

---

## Cum pregatesti Excel-ul

Fisierul Excel (.xlsx) trebuie sa aiba:
- **Primul rand** = capetele de tabel (numele variabilelor)
- **Fiecare rand urmator** = datele unui participant

### Exemplu Excel

| Nume      | Prenume | Specialitate | Numele Institutiei |
|-----------|---------|-------------|-------------------|
| Popescu   | Ion     | Informatica | Universitatea Bucuresti |
| Ionescu   | Maria   | Matematica  | Liceul Teoretic Nr. 1 |
| Vasilescu | Andrei  | Fizica      | Colegiul National |

**IMPORTANT:** Capetele de tabel din Excel trebuie sa se potriveasca cu placeholder-urile din template!

---

## Cum generezi documentele

1. Deschide aplicatia (dublu-click pe `.exe` sau ruleaza `python app.py`)
2. **Selecteaza modelul** - alege template-ul din dropdown sau incarca unul nou
3. **Incarca Excel-ul** - selecteaza fisierul cu datele participantilor
4. **Verifica maparea** - aplicatia mapeaza automat placeholder-urile cu coloanele Excel
5. **Click "Genereaza Tot"** - se descarca automat un ZIP cu toate documentele
6. Documentele sunt salvate si in folderul `Output/` langa aplicatie

---

## Formate suportate

| Format | Tip template | Ce poate face |
|--------|-------------|---------------|
| `.docx` | Word | Inlocuire {placeholder} in text, tabele, header, footer |
| `.txt`  | Text | Inlocuire {placeholder} in text simplu |
| `.md`   | Markdown | Inlocuire {placeholder} in Markdown |
| `.pdf`  | PDF cu form fields | Completare campuri de formular editabile |

**NOTA PDF:** Doar PDF-urile cu campuri de formular editabile sunt suportate. PDF-urile normale (plain text) nu pot fi editate automat. Pentru acestea, foloseste un template DOCX.

---

## Pentru dezvoltatori

### Instalare din sursa

```bash
# Cloneaza repo-ul
git clone https://github.com/DragosAvidal/AutoDocumente.git
cd AutoDocumente

# Instaleaza dependentele
pip install -r requirements.txt

# Ruleaza aplicatia
python app.py
```

### Rulare teste

```bash
pip install -r requirements-dev.txt
pytest -v
```

### Build executabil local

```bash
pip install pyinstaller

# Windows
pyinstaller --name AutoDocumente --onefile --windowed --add-data "templates;templates" --add-data "static;static" --add-data "Modele;Modele" app.py

# macOS/Linux
pyinstaller --name AutoDocumente --onefile --windowed --add-data "templates:templates" --add-data "static:static" --add-data "Modele:Modele" app.py
```

Executabilul va fi in folderul `dist/`.

---

## Probleme frecvente

**"Nu s-au gasit placeholder-uri"**
- Verifica ca template-ul contine `{NumeCamp}` cu acolade
- In DOCX, uneori Word sparge textul in fragmente interne. Incearca sa stergi placeholder-ul si sa-l rescrii dintr-o data

**"PDF-ul nu are campuri editabile"**
- Doar PDF-urile cu AcroForm (campuri de formular) sunt suportate
- Solutie: foloseste un template DOCX in loc de PDF

**Windows: "Windows protected your PC"**
- Click "More info" -> "Run anyway"
- Aplicatia nu este semnata digital, dar este sigura (codul sursa e public)

**Documentele generate au formatare diferita**
- La inlocuirea in DOCX, se pastreaza formatarea primului fragment de text
- Daca ai nevoie de formatare specifica pe placeholder, pune-l intr-un singur "run" (scrie-l dintr-o data, nu copy-paste)

---

## Structura proiect

```
AutoDocumente/
├── app.py              # Aplicatia Flask (server + API)
├── excel_reader.py     # Citire fisiere Excel
├── utils.py            # Utilitare (filenames, ZIP, paths)
├── generators/         # Generatoare per format
│   ├── docx_generator.py
│   ├── pdf_generator.py
│   └── text_generator.py
├── templates/          # HTML pentru GUI
├── static/             # CSS
├── tests/              # Teste automate (pytest)
├── Modele/             # Template-uri document
└── Output/             # Documente generate
```
