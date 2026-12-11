"""Ajout de lignes dans les tableaux de la base Excel, sans abîmer le fichier.

openpyxl n'est PAS utilisé pour écrire : il supprimerait les listes déroulantes de la base.
On modifie directement le XML des feuilles concernées ; tout le reste du fichier est
recopié octet pour octet. Les formules des tableaux (T_Equip, T_Gammes, T_Alias...) sont
recopiées depuis la dernière ligne, et Excel recalcule tout à l'ouverture.
"""
import os
import re
import shutil
import tempfile
import zipfile
from datetime import date, datetime
from pathlib import Path
from xml.sax.saxutils import escape

BACKUP_DIR_NAME = "sauvegardes"


class BaseChangedError(Exception):
    """La base a été modifiée par quelqu'un d'autre depuis sa lecture."""


class KeepFormula:
    """Garder la formule du tableau, avec une valeur déjà calculée (affichée avant recalcul)."""
    def __init__(self, cached):
        self.cached = cached


def backup_base(base_path) -> Path:
    """Copie datée de la base dans sauvegardes/ ; renvoie le chemin de la copie."""
    base_path = Path(base_path)
    folder = base_path.parent / BACKUP_DIR_NAME
    folder.mkdir(exist_ok=True)
    target = folder / f"{base_path.stem}_{datetime.now():%Y-%m-%d_%H%M%S}{base_path.suffix}"
    shutil.copy2(base_path, target)
    return target


def _col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def _num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _sheet_path(z, sheet_name):
    """Chemin XML d'une feuille nommée."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    m = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(escape(sheet_name)), wb)
    if not m:
        raise ValueError(f"Feuille « {sheet_name} » introuvable dans la base.")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rel = re.search(r'<Relationship [^>]*Id="%s"[^>]*/>' % m.group(1), rels).group(0)
    return "xl/" + re.search(r'Target="([^"]+)"', rel).group(1).lstrip("/").removeprefix("xl/")


def _sheet_parts(z, sheet_name):
    """(chemin XML de la feuille, chemin XML de son tableau) pour une feuille nommée."""
    sheet = _sheet_path(z, sheet_name)
    sheet_rels = sheet.replace("worksheets/", "worksheets/_rels/") + ".rels"
    if sheet_rels not in z.namelist():
        raise ValueError(f"La feuille « {sheet_name} » ne contient pas de tableau.")
    # Excel écrit « ../tables/table1.xml » ; d'autres outils écrivent « /xl/tables/table1.xml »
    t = re.search(r'Target="(?:\.\./|/xl/)tables/([^"]+)"', z.read(sheet_rels).decode("utf-8"))
    if not t:
        raise ValueError(f"La feuille « {sheet_name} » ne contient pas de tableau.")
    return sheet, "xl/tables/" + t.group(1)


def table_columns(base_path, sheet_name) -> list:
    """Noms des colonnes du tableau de la feuille, dans l'ordre."""
    with zipfile.ZipFile(base_path) as z:
        _, table_path = _sheet_parts(z, sheet_name)
        table = z.read(table_path).decode("utf-8")
    return [_unescape(n) for n in re.findall(r'<tableColumn [^>]*name="([^"]*)"', table)]


def _unescape(s):
    return (s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
            .replace("&apos;", "'").replace("&amp;", "&"))


def _cell_xml(ref, style, value, template_formula):
    s = f' s="{style}"' if style else ""
    if isinstance(value, KeepFormula) or (value is None and template_formula is not None):
        if template_formula is None:
            raise ValueError(f"Cellule {ref} : pas de formule à recopier.")
        cached = value.cached if isinstance(value, KeepFormula) else None
        if cached is None:
            return f'<c r="{ref}"{s}><f>{template_formula}</f></c>'
        if isinstance(cached, (int, float)) and not isinstance(cached, bool):
            return f'<c r="{ref}"{s}><f>{template_formula}</f><v>{cached}</v></c>'
        return f'<c r="{ref}"{s} t="str"><f>{template_formula}</f><v>{escape(str(cached))}</v></c>'
    if value is None or value == "":
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, (datetime, date)):
        d = value.date() if isinstance(value, datetime) else value
        return f'<c r="{ref}"{s}><v>{(d - date(1899, 12, 30)).days}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'


def _append_to_sheet(sheet, table, rows):
    """Renvoie (xml feuille, xml tableau) avec les lignes ajoutées sous le tableau."""
    m = re.search(r'<table [^>]*ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', table)
    first_col, last_col, end = _col_to_num(m.group(1)), _col_to_num(m.group(3)), int(m.group(4))
    names = [_unescape(n) for n in re.findall(r'<tableColumn [^>]*name="([^"]*)"', table)]
    letters = [_num_to_col(first_col + i) for i in range(len(names))]
    by_name = dict(zip(names, letters))

    row_nums = [int(n) for n in re.findall(r'<row r="(\d+)"', sheet)]
    if row_nums and max(row_nums) != end:
        raise ValueError(f"Le tableau finit ligne {end} mais la feuille a des données jusqu'à la ligne "
                         f"{max(row_nums)}. Ajout annulé, base non modifiée.")
    tpl = re.search(r'<row r="%d"[^>]*>(.*?)</row>' % end, sheet, re.S)
    if end < 2 or not tpl:
        raise ValueError("Le tableau n'a aucune ligne modèle à recopier.")
    template = {}
    for cell in re.finditer(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', tpl.group(1), re.S):
        style = re.search(r's="(\d+)"', cell.group(2))
        f = re.search(r"<f>(.*?)</f>", cell.group(3) or "", re.S)
        template[cell.group(1)] = (style.group(1) if style else None, f.group(1) if f else None)

    xml_rows = []
    for i, values in enumerate(rows, start=1):
        unknown = set(values) - set(by_name)
        if unknown:
            raise ValueError(f"Colonnes inconnues dans le tableau : {', '.join(sorted(unknown))}")
        r = end + i
        cells = []
        for name, col in zip(names, letters):
            style, formula = template.get(col, (None, None))
            cells.append(_cell_xml(f"{col}{r}", style, values.get(name), formula))
        xml_rows.append(f'<row r="{r}">' + "".join(cells) + "</row>")

    new_end = end + len(rows)
    if "<sheetData/>" in sheet:
        sheet = sheet.replace("<sheetData/>", "<sheetData>" + "".join(xml_rows) + "</sheetData>")
    else:
        sheet = sheet.replace("</sheetData>", "".join(xml_rows) + "</sheetData>", 1)
    sheet = re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)\d+"', rf'\g<1>{new_end}"', sheet, count=1)
    table = re.sub(r'(ref="[A-Z]+\d+:%s)%d"' % (_num_to_col(last_col), end), rf'\g<1>{new_end}"', table)
    return sheet, table


def append_rows(base_path, rows_by_sheet: dict, expected_mtime=None):
    """Ajoute des lignes à un ou plusieurs tableaux, en une seule écriture.

    rows_by_sheet : {"Equipements": [{"ID": ..., "Libelle standard": ...}, ...], "Gammes": [...]}
    Les colonnes non fournies reçoivent la formule du tableau (si elle existe) ou restent vides.
    expected_mtime : date de modification lue auparavant ; si la base a changé depuis, rien n'est écrit.
    """
    base_path = Path(base_path)
    _check_mtime(base_path, expected_mtime)
    rows_by_sheet = {k: v for k, v in rows_by_sheet.items() if v}
    if not rows_by_sheet:
        return
    with zipfile.ZipFile(base_path) as z:
        replaced = {}
        for sheet_name, rows in rows_by_sheet.items():
            sheet_path, table_path = _sheet_parts(z, sheet_name)
            sheet, table = _append_to_sheet(z.read(sheet_path).decode("utf-8"),
                                            z.read(table_path).decode("utf-8"), rows)
            replaced[sheet_path], replaced[table_path] = sheet.encode("utf-8"), table.encode("utf-8")
    _write_zip(base_path, replaced)


def append_plain_rows(base_path, sheet_name, rows, expected_mtime=None):
    """Ajoute des lignes sous la dernière ligne d'une feuille SANS tableau (ex. Parametres).

    rows : [[valeur colonne A, valeur colonne B, ...], ...]. Le style de chaque cellule est
    recopié depuis la dernière ligne existante.
    """
    base_path = Path(base_path)
    _check_mtime(base_path, expected_mtime)
    if not rows:
        return
    with zipfile.ZipFile(base_path) as z:
        sheet_path = _sheet_path(z, sheet_name)
        sheet = z.read(sheet_path).decode("utf-8")
        row_nums = [int(n) for n in re.findall(r'<row r="(\d+)"', sheet)]
        end = max(row_nums, default=0)
        styles = {}
        tpl = re.search(r'<row r="%d"[^>]*>(.*?)</row>' % end, sheet, re.S) if end else None
        if tpl:
            for cell in re.finditer(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>)', tpl.group(1)):
                st = re.search(r's="(\d+)"', cell.group(2))
                styles[cell.group(1)] = st.group(1) if st else None
        width = max([len(r) for r in rows] + [len(styles)])
        xml_rows = []
        for i, values in enumerate(rows, start=1):
            r = end + i
            cells = [_cell_xml(f"{_num_to_col(k)}{r}", styles.get(_num_to_col(k)),
                               values[k - 1] if k <= len(values) else None, None) for k in range(1, width + 1)]
            xml_rows.append(f'<row r="{r}">' + "".join(cells) + "</row>")
        if "<sheetData/>" in sheet:
            sheet = sheet.replace("<sheetData/>", "<sheetData>" + "".join(xml_rows) + "</sheetData>")
        else:
            sheet = sheet.replace("</sheetData>", "".join(xml_rows) + "</sheetData>", 1)
        sheet = re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)\d+"', rf'\g<1>{end + len(rows)}"', sheet, count=1)
    _write_zip(base_path, {sheet_path: sheet.encode("utf-8")})


def _check_mtime(base_path, expected_mtime):
    if expected_mtime is not None and abs(os.path.getmtime(base_path) - expected_mtime) > 1e-6:
        raise BaseChangedError("La base a été modifiée depuis son ouverture. Rechargez la page et recommencez.")


def _write_zip(base_path, replaced):
    """Réécrit la base (fichier temporaire puis remplacement) avec les parties XML modifiées."""
    with zipfile.ZipFile(base_path) as z:
        wb = z.read("xl/workbook.xml").decode("utf-8")
        if "fullCalcOnLoad" not in wb:  # Excel recalcule les nouvelles lignes à l'ouverture
            wb = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', wb, count=1)
            replaced["xl/workbook.xml"] = wb.encode("utf-8")

        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=base_path.parent)
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w") as out:
                for info in z.infolist():
                    data = replaced.get(info.filename)
                    out.writestr(info, data if data is not None else z.read(info.filename),
                                 compress_type=info.compress_type)
        except BaseException:
            os.remove(tmp)
            raise
    try:  # le fichier source est refermé : sous Windows, il ne peut pas être remplacé s'il est ouvert
        os.replace(tmp, base_path)
    except PermissionError:
        os.remove(tmp)
        raise PermissionError(f"Impossible d'écrire {base_path.name} : fermez-le dans Excel puis recommencez.")
