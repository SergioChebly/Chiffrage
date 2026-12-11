"""Lecture d'un fichier client, quel que soit son format.

open_client_file(données) renvoie un « classeur » qui se lit comme pd.ExcelFile :
.sheet_names et .parse(feuille, header=..., nrows=...). Le format est reconnu d'après le contenu
du fichier, pas d'après son extension.

    Excel (.xlsx .xlsm .xls .xlsb) et .ods : lus par pandas
    texte (.csv .tsv .txt)                 : séparateur ; tabulation , ou | détecté
    Word (.docx) et PDF                    : tableaux ; à défaut, une ligne de texte par ligne
    scans et photos (PDF image, .jpg .png .tif .bmp .webp) : reconnaissance de caractères (OCR)
"""
import csv
import io
import re
import unicodedata
import zipfile
from xml.etree import ElementTree

import pandas as pd

FORMATS = "Excel (.xlsx, .xlsm, .xls, .xlsb), .ods, .csv, .tsv, .txt, Word (.docx), PDF, images (.jpg, .png…)"
MAX_PAGES_OCR = 20
_IMAGES = (b"\x89PNG", b"\xff\xd8\xff", b"II*\x00", b"MM\x00*", b"BM", b"GIF8")
# Mots qui indiquent qu'une première ligne est une ligne de titres
_TITRES = ("equipement", "designation", "libelle", "nom", "materiel", "description", "installation",
           "quantite", "qte", "reference", "repere", "article", "objet", "type", "lot")
_NS_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


class FormatError(Exception):
    """Fichier illisible ; le message est destiné à l'utilisateur."""


class TableBook:
    """Tableaux extraits d'un fichier non Excel : {nom: [lignes de cellules]}."""

    def __init__(self, tables, ocr=False):
        self.tables = tables
        self.sheet_names = list(tables)
        self.ocr = ocr  # texte reconnu par OCR : à relire

    def parse(self, name, header=0, nrows=None):
        rows = self.tables[name]
        width = max((len(r) for r in rows), default=0)
        rows = [[(c.strip() or None) if isinstance(c, str) else c for c in r] + [None] * (width - len(r))
                for r in rows]
        if header is None:
            return pd.DataFrame(rows[:nrows], columns=range(width))
        titles = rows[header] if header < len(rows) else [None] * width
        columns = []
        for i, title in enumerate(titles):
            base = str(title) if title is not None else f"Unnamed: {i}"
            col, n = base, 1
            while col in columns:
                col, n = f"{base}.{n}", n + 1
            columns.append(col)
        data = rows[header + 1:]
        return pd.DataFrame(data[:nrows], columns=columns)


def open_client_file(file):
    """file : chemin ou fichier ouvert. Renvoie un pd.ExcelFile ou un TableBook ; lève FormatError."""
    if hasattr(file, "read"):
        file.seek(0)
        data = file.read()
    else:
        with open(file, "rb") as f:
            data = f.read()
    if not data:
        raise FormatError("Le fichier est vide.")
    try:
        if data.startswith(b"%PDF"):
            return _read_pdf(data)
        if data.startswith(_IMAGES[:5]) or data.startswith(b"GIF8") or data[8:12] == b"WEBP":
            if not data.startswith(b"BM") or b"\x00" in data[:64]:  # « BM... » peut aussi être du texte
                return _read_image(data)
        if data.startswith(b"PK"):
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                names = set(z.namelist())
                if "word/document.xml" in names:
                    return _read_docx(z.read("word/document.xml"))
            if not ({"xl/workbook.xml", "xl/workbook.bin", "content.xml"} & names):
                raise FormatError(f"Ce type de fichier n'est pas pris en charge. Formats acceptés : {FORMATS}.")
            return pd.ExcelFile(io.BytesIO(data))
        if data.startswith(b"\xd0\xcf\x11\xe0"):  # ancien format Office : seul Excel est lisible
            try:
                return pd.ExcelFile(io.BytesIO(data), engine="xlrd")
            except Exception:
                raise FormatError("Ancien fichier Office illisible (un .doc, un .msg ou un Excel protégé ?). "
                                  "Enregistrez-le en .xlsx ou .docx puis réessayez.")
        return _read_text(data)
    except FormatError:
        raise
    except ImportError as e:
        raise FormatError(f"Une librairie manque pour ce format ({e.name}). Lancez : "
                          "py -m pip install -r requirements.txt")
    except Exception as e:
        raise FormatError(f"Ce fichier n'a pas pu être lu ({type(e).__name__}). Formats acceptés : {FORMATS}.")


def _plain(text):
    t = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z]+", " ", t).strip()


def _with_title(rows):
    """Une liste sur une seule colonne sans titre reçoit le titre « Équipement » (sinon le 1er serait perdu)."""
    if rows and max(len(r) for r in rows) == 1:
        words = _plain(rows[0][0] or "").split()
        if not (0 < len(words) <= 3 and any(w.rstrip("s") in _TITRES for w in words)):
            return [["Équipement"]] + rows
    return rows


# ------------------------------------------------------------------ texte

def _read_text(data):
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = data.decode("utf-16")
    elif b"\x00" in data:
        raise FormatError(f"Ce type de fichier n'est pas pris en charge. Formats acceptés : {FORMATS}.")
    else:
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("cp1252", errors="replace")
    if text.lstrip().startswith("<"):
        raise FormatError("Ce fichier est une page web ou un fichier XML (parfois nommé .xls). "
                          "Ouvrez-le dans Excel et enregistrez-le en .xlsx.")
    lines = text.splitlines()
    sample = [l for l in lines if l.strip()][:30]
    best, best_score = None, (0, 0)
    for sep in (";", "\t", "|", ","):
        widths = [len(r) for r in csv.reader(sample, delimiter=sep)]
        if not widths:
            continue
        mode = max(set(widths), key=widths.count)
        score = (widths.count(mode), mode)
        # une virgule isolée dans des noms ne suffit pas : il faut une majorité de lignes régulières
        if mode > 1 and widths.count(mode) >= 0.8 * len(widths) and score > best_score:
            best, best_score = sep, score
    rows = list(csv.reader(lines, delimiter=best)) if best else [[l] for l in lines]
    while rows and not any(c.strip() for c in rows[-1]):
        rows.pop()
    if not rows:
        raise FormatError("Le fichier ne contient aucun texte.")
    return TableBook({"Texte": _with_title(rows)})


# ------------------------------------------------------------------ Word

def _read_docx(xml):
    body = ElementTree.fromstring(xml).find(_NS_W + "body")

    def text_of(el):
        return "".join(t.text or "" for t in el.iter(_NS_W + "t")).strip()

    tables = []
    for table in body.iter(_NS_W + "tbl"):
        rows = []
        for tr in table.findall(_NS_W + "tr"):
            row = []
            for tc in tr.findall(_NS_W + "tc"):
                row.append(" ".join(filter(None, (text_of(p) for p in tc.findall(_NS_W + "p")))))
                span = tc.find(f"{_NS_W}tcPr/{_NS_W}gridSpan")
                if span is not None:
                    row += [""] * (int(span.get(_NS_W + "val")) - 1)
            rows.append(row)
        if any(any(r) for r in rows):
            tables.append(rows)
    if tables:
        return TableBook(_named(tables))
    rows = [[text_of(p)] for p in body.findall(_NS_W + "p") if text_of(p)]
    if not rows:
        raise FormatError("Ce document Word ne contient ni tableau ni texte.")
    return TableBook({"Texte": _with_title(rows)})


def _named(tables):
    """Nomme les tableaux ; ceux qui ont le même nombre de colonnes sont aussi proposés réunis."""
    out = {}
    if len(tables) > 1 and len({max(map(len, t)) for t in tables}) == 1:
        title, merged = tables[0][0], list(tables[0])
        for t in tables[1:]:
            merged += t[1:] if t[0] == title else t  # titres répétés en haut de chaque page
        out["Tous les tableaux"] = merged
    for i, t in enumerate(tables, start=1):
        out[f"Tableau {i}"] = t
    return out


# ------------------------------------------------------------------ PDF et images

def _read_pdf(data):
    import pdfplumber

    tables, lines = [], []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        n_pages = len(pdf.pages)
        for page in pdf.pages:
            for t in page.extract_tables():
                rows = [[(c or "").replace("\n", " ") for c in r] for r in t]
                if len(rows) > 1 and any(any(r) for r in rows):
                    tables.append(rows)
            lines += [l for l in (page.extract_text() or "").splitlines() if l.strip()]
    if tables:
        return TableBook(_named(tables))
    if lines:  # texte sans tableau tracé : colonnes séparées par de grands espaces si possible
        return TableBook({"Texte": _with_title([re.split(r"\s{2,}|\t", l.strip()) for l in lines])})
    # aucune couche texte : document scanné
    if n_pages > MAX_PAGES_OCR:
        raise FormatError(f"PDF scanné de {n_pages} pages : {MAX_PAGES_OCR} au maximum. Découpez le fichier.")
    import pypdfium2

    doc = pypdfium2.PdfDocument(data)
    try:
        rows = []
        for page in doc:
            rows += _ocr_rows(page.render(scale=3).to_pil())
    finally:
        doc.close()
    return _ocr_book(rows)


def _read_image(data):
    from PIL import Image, ImageOps

    image = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")  # photo de téléphone tournée
    return _ocr_book(_ocr_rows(image))


def _ocr_book(rows):
    if not rows:
        raise FormatError("Aucun texte reconnu dans ce scan ou cette photo. Essayez une image plus nette.")
    width = max(map(len, rows))
    rows = [r + [""] * (width - len(r)) for r in rows]
    return TableBook({"Texte reconnu (OCR)": _with_title(rows)}, ocr=True)


_ocr_engine = None


def _ocr_rows(image):
    """Texte d'une image, remis en lignes et colonnes d'après la position des mots."""
    global _ocr_engine
    import numpy as np
    from rapidocr import RapidOCR

    if _ocr_engine is None:
        _ocr_engine = RapidOCR()
    result = _ocr_engine(np.array(image))
    if result.boxes is None or not len(result.boxes):
        return []
    boxes = []
    for points, text in zip(result.boxes, result.txts):
        xs, ys = [p[0] for p in points], [p[1] for p in points]
        boxes.append((float(min(xs)), float(max(xs)), float(min(ys)), float(max(ys)), text))
    return boxes_to_rows(boxes)


def boxes_to_rows(boxes):
    """boxes : [(gauche, droite, haut, bas, texte)] -> tableau de textes."""
    height = sorted(b[3] - b[2] for b in boxes)[len(boxes) // 2]
    lines = []
    for box in sorted(boxes, key=lambda b: (b[2] + b[3]) / 2):
        middle = (box[2] + box[3]) / 2
        if lines and middle - lines[-1][0] <= height * 0.6:
            lines[-1][1].append(box)
        else:
            lines.append((middle, [box]))
    # colonnes : zones horizontales occupées, d'après les lignes qui ont plusieurs morceaux
    # (un titre seul sur sa ligne ne doit pas réunir les colonnes)
    spans = sorted((b[0], b[1]) for _, line in lines if len(line) > 1 for b in line)
    columns = []
    for left, right in spans:
        if columns and left <= columns[-1][1] + height * 0.5:
            columns[-1][1] = max(columns[-1][1], right)
        else:
            columns.append([left, right])
    columns = columns or [[0.0, 0.0]]

    rows = []
    for _, line in lines:
        row = [""] * len(columns)
        for left, right, _, _, text in sorted(line):
            middle = (left + right) / 2
            i = min(range(len(columns)),
                    key=lambda k: max(columns[k][0] - middle, middle - columns[k][1], 0))
            row[i] = f"{row[i]} {text}".strip()
        rows.append(row)
    return rows
