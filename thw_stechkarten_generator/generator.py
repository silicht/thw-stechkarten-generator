import csv
import pathlib
import re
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
    DIFF_CARDS_PDF_FILENAME = "geaenderte-stechkarten.pdf"
    DIFF_CARDS_HTML_FILENAME = "geaenderte-stechkarten.html"
    CAPTION_PDF_FILENAME = "legende.pdf"
    CAPTION_HTML_FILENAME = "legende.html"
    OVERVIEW_CSV_FILENAME = "ueberblick.csv"

    def __init__(self, input_file: pathlib.Path, previous_input_file: pathlib.Path, output_directory: pathlib.Path, temp_path: pathlib.Path):
        self.input_file = input_file
        self.previous_input_file = previous_input_file
        self.output_path = output_directory or input_file.parent
        self.temp_path = temp_path or pathlib.Path(tempfile.TemporaryDirectory().name)

    def run(self):
        print("Run MagnetGenerator")

        print("Daten-Datei: " + str(self.input_file))
        if self.previous_input_file:
            print("Erstelle nur Änderungen seit Daten-Datei: " + str(self.previous_input_file))

        print("Ausgabe-Verzeichnis: " + str(self.output_path))

        print("\n# Daten einlesen...")
        input_workbook = openpyxl.load_workbook(filename=self.input_file)
        helfer_list = self._load_data(input_workbook)

        print("\n# Erstelle Überblick...")
        self._generate_overview(helfer_list, self.output_path / self.OVERVIEW_CSV_FILENAME)

        print("\n# Erstelle Barcodes...")
        self._generate_barcodes(helfer_list)

        print("\n# Erstelle Alle Stechkarten...")
        stechkarten_html_file = self._generate_stechkarten_html(helfer_list, self.CARDS_HTML_FILENAME)
        self._generate_pdf(stechkarten_html_file, self.output_path / self.CARDS_PDF_FILENAME)

        print("\n# Erstelle Legende...")
        legende_html_file = self._generate_legende_html(input_workbook, self.CAPTION_HTML_FILENAME)
        self._generate_pdf(legende_html_file, self.output_path / self.CAPTION_PDF_FILENAME)

        if self.previous_input_file:
            print("\n# Vorherige Daten einlesen...")
            previous_input_workbook = openpyxl.load_workbook(filename=self.previous_input_file)
            previous_helfer_list = self._load_data(previous_input_workbook)

            print("\n# Erstelle Barcodes für vorherige Helfer...")
            self._generate_barcodes(previous_helfer_list)

            print("\n# Helferdaten auf Änderungen prüfen...")
            changed_helfer_list = self._get_changed_helfer(helfer_list, previous_helfer_list)

            print("\n# Erstelle Geänderte Stechkarten...")
            changed_stechkarten_html_file = self._generate_stechkarten_html(changed_helfer_list, self.DIFF_CARDS_HTML_FILENAME)
            self._generate_pdf(changed_stechkarten_html_file, self.output_path / self.DIFF_CARDS_PDF_FILENAME)

        print("\n# Fertig!")

    def _get_changed_helfer(self, helfer_list, previous_helfer_list):
        result = []
        for helfer in helfer_list:
            previous_helfer = self._find_helfer(previous_helfer_list, helfer["vorname"], helfer["nachname"])

            if not previous_helfer:
                print(f"Neuer Helfer: {helfer['vorname']} {helfer['nachname']}")
                result.append(helfer)
                continue

            if helfer != previous_helfer:
                print(f"Geänderter Helfer: {helfer['vorname']} {helfer['nachname']}")
                result.append(helfer)
                continue

        for previous_helfer in previous_helfer_list:
            helfer = self._find_helfer(helfer_list, previous_helfer["vorname"], previous_helfer["nachname"])

            if not helfer:
                print(f"Ausgeschiedener Helfer: {previous_helfer['vorname']} {previous_helfer['nachname']}")
                previous_helfer["status"] = "Ausgeschieden"
                result.append(previous_helfer)
                continue

        return result

    def _load_data(self, workbook):
        helfer_list = self._load_helfer(workbook)
        self._load_qualifikationen(workbook, helfer_list)
        self._load_symbols(workbook, helfer_list)
        self._load_helfernummern(workbook, helfer_list)
        return helfer_list

    @staticmethod
    def _load_helfer(workbook):
        helfer_list = []

        for row in workbook["Helfer"]:
            if row[0].value == "Nachname" or row[0].value is None:
                continue
            helfer = {
                "nachname": row[0].value,
                "vorname": row[1].value,
                "status": row[2].value,
                "einheit": "JuGr" if row[2].value == "JHe" else row[4].value or "",
                "position": "Junghelfer/in" if row[2].value == "JHe" else row[5].value or "Nicht positioniert",
                "experte": True if row[10].value == "bestätigt" else False,
                "anwaerter": row[5].value == "Helferanwärter/in",
                "funktionen": [],
            }
            helfer["position"] = helfer["position"].replace(" (Reserve)", "")
            helfer_list.append(helfer)

        print(f"{len(helfer_list)} Helfer geladen")

        return helfer_list

    @staticmethod
    def _find_helfer(helfer_list, vorname: str, nachname: str):
        for h in helfer_list:
            if h["vorname"] == vorname and h["nachname"] == nachname:
                return h

    @staticmethod
    def _load_qualifikationen(workbook, helfer_list):
        number_of_qualifikationen = 0
        for q in workbook["Qualifikationszuordnung"]:
            quelle = q[0].value
            qualifikation = q[1].value

            if quelle == 'Quelle':
                continue

            quali_column = 7 if quelle == 'Funktionen' else 8

            for i in workbook[quelle]:
                if i[quali_column].value == qualifikation:
                    helfer = Generator._find_helfer(helfer_list, i[4].value, i[3].value)
                    if helfer is None:
                        continue
                    helfer["funktionen"].append({
                        "name": q[1].value,
                        "short": q[2].value,
                        "backgroundcolor": q[3].value,
                        "fontcolor": q[4].value,
                        "extends": q[6].value
                    })
                    number_of_qualifikationen = number_of_qualifikationen + 1

        print(f"{number_of_qualifikationen} Qualifikationen geladen")

        # Remove extended qualifications
        for h in helfer_list:
            for f in h['funktionen']:
                if f['extends']:
                    extends = f['extends'].split(',')
                    for e in extends:
                        h['funktionen'] = [ff for ff in h['funktionen'] if ff['short'] != e]

    @staticmethod
    def _load_symbols(workbook, helfer_list):
        group_regex = re.compile(r'(\d\. (TZ/)?)?(?P<einheit>.+)')

        for h in helfer_list:
            filename = "Helfer.svg"

            einheit_search = group_regex.search(h["einheit"])
            if einheit_search:
                shorted_einheit = einheit_search.group('einheit')

                for symbol in workbook["Symbolzuordnung"]:
                    if shorted_einheit == symbol[0].value:
                        filename = symbol[1].value
                        continue

            symbol_path = pathlib.Path(__file__).parent / f"THW_Einheiten/{filename}"
            h["symbol"] = f"file://{symbol_path}"

    @staticmethod
    def _load_helfernummern(workbook, helfer_list):
        counter_ausweis = 0
        counter_zusatz = 0
        counter_keine_helfernummer = 0
        for h in helfer_list:
            for ausweis in workbook["Helferausweise"]:
                if ausweis[1].value == h["nachname"] and ausweis[2].value == h["vorname"]:
                    h["ausweisnummer"] = ausweis[6].value
                    counter_ausweis = counter_ausweis + 1

            for nummer in workbook["Zusätzliche Helfernummern"]:
                if nummer[0].value == h["nachname"] and nummer[1].value == h["vorname"]:
                    h["ausweisnummer"] = nummer[2].value
                    counter_zusatz = counter_zusatz + 1

            if h.get("ausweisnummer") is None:
                counter_keine_helfernummer = counter_keine_helfernummer + 1

        print(f"{counter_ausweis} Helferausweise geladen")
        print(f"{counter_zusatz} zusätzliche Helfernummern geladen")

        if counter_keine_helfernummer > 0:
            print(f"Es fehlen {counter_keine_helfernummer} Helfernummern:\n")

            for h in helfer_list:
                if h.get("ausweisnummer") is None:
                    print(f"{h["nachname"]}, {h["vorname"]}")

            print("\nBitte in Tabelle \"Zusätzliche Helfernummern\" aufnehmen!")

    def _generate_barcodes(self, helfer_list):
        Path(self.temp_path).joinpath("barcodes").mkdir(parents=True, exist_ok=True)

        counter = 0
        for h in helfer_list:
            if "ausweisnummer" in h:
                Code128(h["ausweisnummer"], writer=SVGWriter()).save(
                    f"{self.temp_path}/barcodes/{h["ausweisnummer"]}", {})

                h["ausweisimage"] = f"barcodes/{h["ausweisnummer"]}.svg"

                counter = counter + 1

        print(f"{counter} Barcodes erstellt")

    def _generate_stechkarten_html(self, helfer_list, html_filename) -> pathlib.Path:
        env = Environment(loader=PackageLoader("thw_stechkarten_generator"), autoescape=select_autoescape())
        template = env.get_template("stechkarten.html")
        result = template.render(helfer=helfer_list)

        temp_html_file = self.temp_path / html_filename
        self._generate_html(result, temp_html_file)

        return temp_html_file

    def _generate_legende_html(self, workbook, html_filename) -> pathlib.Path:
        qualifikationen = []

        for q in workbook["Qualifikationszuordnung"]:
            if q[2].value == "Kurzname":
                continue

            qualifikationen.append({
                "quelle": q[0].value,
                "qualifikation": q[1].value,
                "short": q[2].value,
                "backgroundcolor": q[3].value,
                "fontcolor": q[4].value
            })

        env = Environment(loader=PackageLoader("thw_stechkarten_generator"), autoescape=select_autoescape())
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

    @staticmethod
    def _generate_overview(helfer_list, output_file: pathlib.Path):
        columns = [ "nachname", "vorname", "position" ]

        for h in helfer_list:
            for f in h['funktionen']:
                if not f['short'] in columns:
                    columns.append(f['short'])

        rows = []
        for h in helfer_list:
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
