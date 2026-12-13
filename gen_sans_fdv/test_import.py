"""Vérifie l'import des différents formats de fichiers clients et la prise en compte des quantités.

Lancer :  py -m unittest test_import -v
Les fichiers d'essai sont fabriqués en mémoire ; la base est seulement lue (fermez-la dans Excel).
Les formats .xls et .xlsb ne sont pas testés ici (aucune librairie pour en fabriquer).
"""
import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

import services as S
from client_reader import FormatError, boxes_to_rows, open_client_file

TITRES = ["Désignation", "Quantité"]
LIGNES = [["Adoucisseur", "3"], ["Chaudière gaz", "2"], ["Pompe de relevage", "12"]]
TABLE = [TITRES] + LIGNES


def _excel(engine):
    out = io.BytesIO()
    pd.DataFrame(LIGNES, columns=TITRES).to_excel(out, index=False, engine=engine)
    return out


def _texte(sep, encodage):
    return io.BytesIO("\r\n".join(sep.join(r) for r in TABLE).encode(encodage))


def _docx():
    cell = "<w:tc><w:p><w:r><w:t>{}</w:t></w:r></w:p></w:tc>"
    rows = "".join("<w:tr>" + "".join(cell.format(c) for c in r) + "</w:tr>" for r in TABLE)
    xml = ('<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/'
           f'wordprocessingml/2006/main"><w:body><w:tbl>{rows}</w:tbl></w:body></w:document>')
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        z.writestr("word/document.xml", xml.encode("utf-8"))
    return out


def _pdf():
    """PDF texte minimal avec un tableau tracé (2 colonnes)."""
    xs, top, h = [50, 300, 400], 750, 25
    ops = [f"{x} {top} m {x} {top - h * len(TABLE)} l S" for x in xs]
    ops += [f"{xs[0]} {top - h * i} m {xs[-1]} {top - h * i} l S" for i in range(len(TABLE) + 1)]
    for i, row in enumerate(TABLE):
        for x, value in zip(xs, row):
            ops.append(f"BT /F1 11 Tf {x + 5} {top - h * i - 17} Td ({value}) Tj ET")
    stream = "\n".join(ops).encode("cp1252")
    objects = [b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
               b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R "
               b"/Resources << /Font << /F1 5 0 R >> >> >>",
               b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream",
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"]
    out, offsets = bytearray(b"%PDF-1.4\n"), []
    for n, body in enumerate(objects, start=1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % n + body + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1)
    out += b"".join(b"%010d 00000 n \n" % o for o in offsets)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (len(objects) + 1, xref)
    return io.BytesIO(bytes(out))


def _scan(fmt):
    """Image nette d'une liste à 2 colonnes (comme un scan de bonne qualité)."""
    image = Image.new("RGB", (1200, 500), "white")
    draw, font = ImageDraw.Draw(image), ImageFont.truetype("arial.ttf", 40)
    for i, (nom, qte) in enumerate(TABLE):
        draw.text((80, 60 + 90 * i), nom, fill="black", font=font)
        draw.text((800, 60 + 90 * i), qte, fill="black", font=font)
    out = io.BytesIO()
    image.save(out, fmt)
    return out


class TestFormats(unittest.TestCase):
    def verifier(self, fichier):
        info = S.import_client_file(fichier)
        self.assertEqual(info["column"], info["columns"][0])
        self.assertEqual(info["quantity_column"], info["columns"][1])
        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(S, "SESSIONS_DIR", Path(tmp)):
            session = S.run_matching(fichier, info["sheet"], info["header_row"], info["column"], "Essai",
                                     qty_column=info["quantity_column"])
        self.assertEqual([l["quantite"] for l in session["lignes"]], [3, 2, 12])
        self.assertEqual(len(session["lignes"]), 3)
        return info, session

    def test_xlsx(self):
        self.verifier(_excel("openpyxl"))

    def test_ods(self):
        self.verifier(_excel("odf"))

    def test_csv_point_virgule_ansi(self):
        _, session = self.verifier(_texte(";", "cp1252"))
        self.assertEqual(session["lignes"][1]["nom"], "Chaudière gaz")

    def test_csv_virgule_et_tabulation(self):
        self.verifier(_texte(",", "utf-8"))
        self.verifier(_texte("\t", "utf-16"))

    def test_word(self):
        self.verifier(_docx())

    def test_pdf_avec_tableau(self):
        self.verifier(_pdf())

    def test_image(self):
        info, _ = self.verifier(_scan("PNG"))
        self.assertTrue(info["ocr"])

    def test_pdf_scanne(self):
        info, _ = self.verifier(_scan("PDF"))
        self.assertTrue(info["ocr"])

    def test_liste_sans_titre(self):
        book = open_client_file(io.BytesIO("Adoucisseur\nPompe de relevage\n".encode()))
        self.assertEqual(book.parse("Texte")["Équipement"].tolist(), ["Adoucisseur", "Pompe de relevage"])

    def test_formats_refuses(self):
        for data in (b"", b"\x00\x01\x02binaire", b"<html><table></table></html>"):
            with self.assertRaises(FormatError):
                open_client_file(io.BytesIO(data))
        with self.assertRaises(S.ValidationError):
            S.import_client_file(io.BytesIO(b"\x00\x01\x02binaire"))

    def test_colonnes_ocr(self):
        boxes = [(0, 300, 0, 20, "Titre seul très large de la page entière"),
                 (0, 100, 40, 60, "Nom"), (200, 240, 40, 60, "Qté"),
                 (0, 120, 80, 100, "Pompe"), (210, 220, 81, 101, "4")]
        self.assertEqual(boxes_to_rows(boxes)[1:], [["Nom", "Qté"], ["Pompe", "4"]])


class TestQuantites(unittest.TestCase):
    """PLB-OSM-01 : 9,88 h/an pour un équipement, dont 5,72 en N1 (temps unitaire N1 : 0,11 h)."""

    def session(self, **ligne):
        base = {"ligne": 2, "nom": "Osmoseur", "decision": S.AUTO, "choix": {"id": "PLB-OSM-01", "type": S.CHOIX_AUTO}}
        return {"colonne_quantite": "Qté", "lignes": [{**base, **ligne}]}

    def test_heures_multipliees(self):
        k = {"valeurs": {"coeff_correctif": 0.1, "coeff_conduite": 0.0, "coeff_encadrement": 0.0, "coeff_GMAO": 0.0}}
        row = S.results_table(self.session(quantite=3), k).iloc[0]
        self.assertEqual(row["Qté"], 3)
        self.assertAlmostEqual(row["Heures/an total"], 29.64)
        self.assertAlmostEqual(row["Total h/an N1"], 17.16)
        self.assertAlmostEqual(row["Temps unitaire N1 (h)"], 0.11)
        self.assertAlmostEqual(row["Heures/an Sous-traitant"], 9.24)
        self.assertAlmostEqual(row["h/an correctif"], 2.96)
        # la base n'est pas modifiée par la multiplication
        self.assertAlmostEqual(S.equipment_info("PLB-OSM-01")["heures"]["total"], 9.88)

    def test_quantite_vide_comptee_un(self):
        s = self.session(quantite=None, quantite_illisible="env. 4")
        row = S.results_table(s, {"valeurs": dict.fromkeys(["coeff_correctif", "coeff_conduite", "coeff_encadrement", "coeff_GMAO"], 0.0)}).iloc[0]
        self.assertEqual(row["Qté"], 1)
        self.assertAlmostEqual(row["Heures/an total"], 9.88)
        self.assertEqual(S.quantity_alerts(s), ["Quantité illisible, comptée 1 : ligne 2 (« env. 4 »)"])
        self.assertIn("vide", S.quantity_alerts(self.session(quantite=None))[0])

    def test_zero_et_lecture(self):
        self.assertEqual(S.line_quantity({"quantite": 0}), 0)
        self.assertEqual(S.parse_quantity("2,5"), (2.5, None))
        self.assertEqual(S.parse_quantity("1 200"), (1200, None))
        self.assertEqual(S.parse_quantity("deux"), (None, "deux"))

    def test_titres_de_colonne(self):
        for titre in ("Qté", "QUANTITE", "Nb", "Qté installée", "Nombre"):
            self.assertEqual(S._detect_quantity_column(pd.DataFrame(columns=["Nom", titre]), "Nom"), titre)
        self.assertIsNone(S._detect_quantity_column(pd.DataFrame(columns=["Nom", "Niveau"]), "Nom"))


if __name__ == "__main__":
    unittest.main()
