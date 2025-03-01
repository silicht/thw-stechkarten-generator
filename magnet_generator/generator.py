import csv
import os
import pathlib
import tempfile
from pathlib import Path

import openpyxl
from barcode import Code128
from barcode.writer import SVGWriter
from jinja2 import Environment, PackageLoader, select_autoescape
from weasyprint import HTML


class Generator:
    def __init__(self, input_file: str, output_file: str, temp_path: pathlib.Path):
        self.workbook = openpyxl.load_workbook(filename=input_file)
        self.helfer = []
        self.output_file = output_file
        self.output_path = os.path.dirname(self.output_file)
        self.temp_path = temp_path or tempfile.TemporaryDirectory()

    def run(self):
        print("Run MagnetGenerator\n")

        print("Daten einlesen...")
        self._load_helfer()
        self._load_qualifikation("Funktionen", 7)
        self._load_qualifikation("Berechtigungen", 8)
        self._load_qualifikation("Gesundheitsvorsorge", 8)
        self._load_symbols()
        self._load_helfernummern()

        print("\nDateien generieren...")
        self._generate_barcodes()
        self._generate_html()
        self._generate_pdf()
        self._generate_overview()
        self._generate_legende()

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

    def _load_qualifikation(self, qualifikation, column_qualikation):
        counter = 0
        for funktion in self.workbook[qualifikation]:
            helfer = self._find_helfer(vorname=funktion[4].value, nachname=funktion[3].value)
            qz = self._find_qualifikationszuordnung(qualifikation, funktion[column_qualikation].value)
            if helfer is not None and qz is not None:
                counter = counter + 1
                helfer["funktionen"].append({
                    "name": qz[1].value,
                    "short": qz[2].value,
                    "backgroundcolor": qz[3].value,
                    "fontcolor": qz[4].value,
                })
        print(f"{counter} {qualifikation} geladen")

    def _find_helfer(self, vorname: str, nachname: str):
        for h in self.helfer:
            if h["vorname"] == vorname and h["nachname"] == nachname:
                return h

    def _find_qualifikationszuordnung(self, quelle: str, qualifikation: str):
        for z in self.workbook["Qualifikationszuordnung"]:
            if z[0].value == quelle and z[1].value == qualifikation:
                return z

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

    def _generate_html(self):
        env = Environment(loader=PackageLoader("magnet_generator"), autoescape=select_autoescape())
        template = env.get_template("stechkarten.html")

        result = template.render(helfer=self.helfer)

        self.temp_html_file = self.temp_path / "output.html"

        output_file = open(self.temp_html_file, "w")
        output_file.write(result)
        output_file.close()

        print(f"Temporäre HTML-Datei erstellt: {self.temp_html_file}")

    def _generate_pdf(self):
        HTML(filename=self.temp_html_file).write_pdf(self.output_file)
        print(f"Stechkarten (PDF) erstellt: {self.output_file}")

    def _generate_overview(self):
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

        overview_file = self.temp_path / "overview.csv"
        with open(overview_file, 'w', newline='') as csvfile:
            overview_writer = csv.writer(csvfile)
            overview_writer.writerow(columns)
            overview_writer.writerows(rows)

        print(f"Übersicht erstellt: {overview_file}")

    def _generate_legende(self):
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

        legende_file = self.temp_path / "legende.pdf"
        HTML(string=result).write_pdf(legende_file)

        print(f"Legende (PDF) erstellt: {legende_file}")
