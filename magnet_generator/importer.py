import os
from pathlib import Path

import openpyxl
from barcode import Code128
from barcode.writer import SVGWriter
from jinja2 import Environment, PackageLoader, select_autoescape


class Importer:
    def __init__(self, input_file: str, output_file: str):
        self.workbook = openpyxl.load_workbook(filename=input_file)
        self.helfer = []
        self.output_file = output_file
        self.output_path = os.path.dirname(self.output_file)

    def run(self):
        self._load_helfer()
        self._load_qualifikationen()
        self._load_symbols()
        self._generate_barcodes()
        self._generate_html()

    def _load_helfer(self):
        self.helfer = []

        for helfer in self.workbook["Helfer"]:
            if helfer[0].value == "Nachname":
                continue

            self.helfer.append({
                "nachname": helfer[0].value,
                "vorname": helfer[1].value,
                "status": helfer[2].value,
                "einheit": helfer[4].value,
                "position": helfer[5].value,
                "experte": True if helfer[10].value == "bestätigt" else False,
                "qualifikationen": []
            })

    def _load_qualifikationen(self):

        for quali in self.workbook["Qualifikationen"]:
            helfer = self._find_helfer(vorname=quali[4].value, nachname=quali[3].value)
            if helfer is not None:
                helfer["qualifikationen"].append(quali[7].value)

    def _find_helfer(self, vorname: str, nachname: str):
        for h in self.helfer:
            if h["vorname"] == vorname and h["nachname"] == nachname:
                return h

    def _load_symbols(self):
        for h in self.helfer:
            for symbol in self.workbook["Symbolzuordnung"]:
                if h["einheit"] == symbol[0].value:
                    h["symbol"] = symbol[1].value
                    continue

    def _generate_barcodes(self):

        Path(self.output_path).joinpath("barcodes").mkdir(parents=True, exist_ok=True)

        for h in self.helfer:
            for ausweis in self.workbook["Helferausweise"]:
                if "ausweisnummer" in h:
                    continue

                if ausweis[1].value == h["nachname"] and ausweis[2].value == h["vorname"]:
                    # rv = BytesIO()
                    # Code128(ausweis[6].value, writer=SVGWriter()).write(rv)
                    # h["ausweisimage"] = rv.getvalue().decode("utf-8")
                    absolute_path = Code128(ausweis[6].value, writer=SVGWriter()).save(
                        f"{self.output_path}/barcodes/{ausweis[6].value}", {})

                    h["ausweisimage"] = absolute_path.replace(self.output_path, "")

                    continue

    def _generate_html(self):
        env = Environment(loader=PackageLoader("magnet_generator"), autoescape=select_autoescape())
        template = env.get_template("stechkarten.html")

        result = template.render(helfer=self.helfer)

        output_file = open(self.output_file, "w")
        output_file.write(result)
        output_file.close()
