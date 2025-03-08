import csv
import pathlib
import tempfile
from pathlib import Path

import openpyxl
from barcode import Code128
from barcode.writer import SVGWriter
from jinja2 import Environment, PackageLoader, select_autoescape
from weasyprint import HTML


class Generator:
    CARDS_PDF_FILENAME = "stechkarten.pdf"
    CARDS_HTML_FILENAME = "stechkarten.html"
    CAPTION_PDF_FILENAME = "legende.pdf"
    CAPTION_HTML_FILENAME = "legende.html"
    OVERVIEW_CSV_FILENAME = "ueberblick.csv"

    def __init__(self, input_file: pathlib.Path, output_directory: pathlib.Path, temp_path: pathlib.Path):
        self.input_file = input_file
        self.workbook = openpyxl.load_workbook(filename=input_file)
        self.output_path = output_directory
        self.temp_path = temp_path or tempfile.TemporaryDirectory()

        self.helfer = []

    def run(self):
        print("Run MagnetGenerator")

        print("Daten-Datei:\t\t\t" + str(self.input_file))
        print("Ausgabe-Verzeichnis:\t" + str(self.output_path))

        print("\n# Daten einlesen...")
        self._load_helfer()
        self._load_qualifikationen()
        self._load_symbols()
        self._load_helfernummern()
        self._generate_barcodes()

        print("\n# Erstelle Stechkarten...")
        stechkarten_html_file = self._generate_stechkarten_html(self.CARDS_HTML_FILENAME)
        self._generate_pdf(stechkarten_html_file, self.output_path / self.CARDS_PDF_FILENAME)

        print("\n# Erstelle Legende...")
        legende_html_file = self._generate_legende_html(self.CAPTION_HTML_FILENAME)
        self._generate_pdf(legende_html_file, self.output_path / self.CAPTION_PDF_FILENAME)

        print("\n# Erstelle Überblick...")
        self._generate_overview(self.output_path / self.OVERVIEW_CSV_FILENAME)

        print("\n# Fertig!")

    def _load_helfer(self):
        self.helfer = []

        for helfer in self.workbook["Helfer"]:
            if helfer[0].value == "Nachname" or helfer[0].value is None:
                continue
            helfer = {
                "nachname": helfer[0].value,
                "vorname": helfer[1].value,
                "status": helfer[2].value,
                "einheit": "JuGR" if helfer[2].value == "JHe" else helfer[4].value or "",
                "position": "Junghelfer/in" if helfer[2].value == "JHe" else helfer[5].value or "Nicht positioniert",
                "experte": True if helfer[10].value == "bestätigt" else False,
                "anwaerter": helfer[5].value == "Helferanwärter/in",
                "funktionen": [],
            }
            helfer["position"] = helfer["position"].replace(" (Reserve)", "")
            self.helfer.append(helfer)

        print(f"{len(self.helfer)} Helfer geladen")

    def _find_helfer(self, vorname: str, nachname: str):
        for h in self.helfer:
            if h["vorname"] == vorname and h["nachname"] == nachname:
                return h

    def _load_qualifikationen(self):
        for q in self.workbook["Qualifikationszuordnung"]:
            quelle = q[0].value
            qualifikation = q[1].value

            if quelle == 'Quelle':
                continue

            quali_column = 7 if quelle == 'Funktionen' else 8

            for i in self.workbook[quelle]:
                if i[quali_column].value == qualifikation:
                    helfer = self._find_helfer(i[4].value, i[3].value)
                    if helfer is None:
                        continue
                    helfer["funktionen"].append({
                        "name": q[1].value,
                        "short": q[2].value,
                        "backgroundcolor": q[3].value,
                        "fontcolor": q[4].value,
                        "extends": q[6].value
                    })

        # Remove extended qualifications
        for h in self.helfer:
            for f in h['funktionen']:
                if f['extends']:
                    extends = f['extends'].split(',')
                    for e in extends:
                        h['funktionen'] = [ff for ff in h['funktionen'] if ff['short'] != e]

    def _load_symbols(self):
        for h in self.helfer:
            filename = "Helfer.svg"

            for symbol in self.workbook["Symbolzuordnung"]:
                if h["einheit"] == symbol[0].value:
                    filename = symbol[1].value
                    continue

            symbol_path = pathlib.Path(__file__).parent / f"THW_Einheiten/{filename}"
            h["symbol"] = f"file://{symbol_path}"

    def _load_helfernummern(self):
        counter_ausweis = 0
        counter_zusatz = 0
        counter_keine_helfernummer = 0
        for h in self.helfer:
            for ausweis in self.workbook["Helferausweise"]:
                if ausweis[1].value == h["nachname"] and ausweis[2].value == h["vorname"]:
                    h["ausweisnummer"] = ausweis[6].value
                    counter_ausweis = counter_ausweis + 1

            for nummer in self.workbook["Zusätzliche Helfernummern"]:
                if nummer[0].value == h["nachname"] and nummer[1].value == h["vorname"]:
                    h["ausweisnummer"] = nummer[2].value
                    counter_zusatz = counter_zusatz + 1

            if h.get("ausweisnummer") is None:
                counter_keine_helfernummer = counter_keine_helfernummer + 1

        print(f"{counter_ausweis} Helferausweise geladen")
        print(f"{counter_zusatz} zusätzliche Helfernummern geladen")

        if counter_keine_helfernummer > 0:
            print(f"Es fehlen {counter_keine_helfernummer} Helfernummern:\n")

            for h in self.helfer:
                if h.get("ausweisnummer") is None:
                    print(f"{h["nachname"]}, {h["vorname"]}")

            print("\nBitte in Tabelle \"Zusätzliche Helfernummern\" aufnehmen!")

    def _generate_barcodes(self):
        Path(self.temp_path).joinpath("barcodes").mkdir(parents=True, exist_ok=True)

        counter = 0
        for h in self.helfer:
            if "ausweisnummer" in h:
                absolute_path = Code128(h["ausweisnummer"], writer=SVGWriter()).save(
                    f"{self.temp_path}/barcodes/{h["ausweisnummer"]}", {})

                h["ausweisimage"] = f"barcodes/{h["ausweisnummer"]}.svg"

                counter = counter + 1

        print(f"{counter} Barcodes erstellt")

    def _generate_stechkarten_html(self, html_filename) -> pathlib.Path:
        env = Environment(loader=PackageLoader("magnet_generator"), autoescape=select_autoescape())
        template = env.get_template("stechkarten.html")
        result = template.render(helfer=self.helfer)

        temp_html_file = self.temp_path / html_filename
        self._generate_html(result, temp_html_file)

        return temp_html_file

    def _generate_legende_html(self, html_filename) -> pathlib.Path:
        qualifikationen = []

        for q in self.workbook["Qualifikationszuordnung"]:
            if q[2].value == "Kurzname":
                continue

            qualifikationen.append({
                "quelle": q[0].value,
                "qualifikation": q[1].value,
                "short": q[2].value,
                "backgroundcolor": q[3].value,
                "fontcolor": q[4].value
            })

        env = Environment(loader=PackageLoader("magnet_generator"), autoescape=select_autoescape())
        template = env.get_template("legende.html")
        result = template.render(qualifikationen=qualifikationen)

        temp_html_file = self.temp_path / html_filename
        self._generate_html(result, temp_html_file)

        return temp_html_file

    @staticmethod
    def _generate_html(content: str, html_filename: str):
        with open(html_filename, "w") as output_file:
            output_file.write(content)
            output_file.close()

        print(f"HTML erstellt: {html_filename}")

    @staticmethod
    def _generate_pdf(html_file: pathlib.Path, pdf_file: pathlib.Path):
        HTML(filename=html_file).write_pdf(pdf_file)
        print(f"PDF erstellt: {pdf_file}")

    def _generate_overview(self, output_file: pathlib.Path):
        columns = [ "nachname", "vorname", "position" ]

        for h in self.helfer:
            for f in h['funktionen']:
                if not f['short'] in columns:
                    columns.append(f['short'])

        rows = []
        for h in self.helfer:
            row = [''] * len(columns)
            row[0] = h['nachname']
            row[1] = h['vorname']
            row[2] = h['position']

            for f in h['funktionen']:
                row[columns.index(f['short'])] = 'TRUE'

            rows.append(row)

        with open(output_file, 'w', newline='') as csvfile:
            overview_writer = csv.writer(csvfile)
            overview_writer.writerow(columns)
            overview_writer.writerows(rows)

        print(f"Übersicht erstellt: {output_file}")
