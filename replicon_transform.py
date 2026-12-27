"""
Transforms the Replicon export (replicon.csv) into an Excel workbook with
Excel tables. Replaces the "raw" and "all projects" Power Query steps.

Output sheets and tables:
  Saisies     table "Saisies"     one row per time entry (worked or absence)
              Ressource, Date, Semaine, Type, Code, Nom, Heures, Jours,
              Commentaire; total row on Jours (follows the table filters)
  Projets     table "Projets"     one row per project code
              Code, Nom, Description, Type de saisie, Chef de projet,
              Heures totales, Jours totaux
  Conversion  table "Conversion"  hours -> days (a full day is 7 or 7.33 hours
              depending on the resource's contract)
  Paramètres  table "Parametres"  fallback hours per day, source file,
              generation time

Rules:
  - Worked entry: row with a project code, activity "01 - Heures standard",
    and hours worked > 0 (or a comment, which is kept even with no hours).
  - Absence entry: row with an absence type and absence hours > 0.
    Absences have no code in Replicon, so Code stays empty; Nom holds the
    absence type.
  - Every other row (empty day placeholders, project lines without hours)
    is dropped.
  - Project attributes go to the Projets table only; the comment stays on
    the time entry.
  - Jours: looked up in the Conversion table; an hour value missing from it
    is divided by the fallback "Heures par jour" parameter, and reported.
  - The workbook can carry a company sensitivity label (site.json), so Excel
    does not ask for one before editing.

Usage:  py replicon_transform.py replicon.csv replicon.xlsx
Requires: openpyxl
"""

import csv
import os
import re
import sys
from collections import OrderedDict
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo

# ------------------------------------------------------------------
# Source columns (Replicon export headers)
# ------------------------------------------------------------------

COL_USER = "Nom d'utilisateur"
COL_DATE = "Date d'entrée"
COL_ACTIVITY = "Nom de l'activité"
COL_ABSENCE = "Type d'absence"
COL_PROJECT_NAME = "Nom du projet"
COL_PROJECT_CODE = "Code du projet"
COL_PROJECT_DESC = "Description du projet"
COL_ENTRY_TYPE = "Type d'entrée de tâche Time & Expense"
COL_WORKED = "Heures travaillées"
COL_OFF = "Heures d'absences"
COL_COMMENT = "Commentaires"
COL_MANAGER = "Chef de projet"

REQUIRED = [COL_USER, COL_DATE, COL_ACTIVITY, COL_ABSENCE, COL_PROJECT_NAME,
            COL_PROJECT_CODE, COL_WORKED, COL_OFF, COL_COMMENT]
OPTIONAL = [COL_PROJECT_DESC, COL_ENTRY_TYPE, COL_MANAGER]

STANDARD_ACTIVITY = "01 - Heures standard"

# Hours -> days. A full day is 7.00 h or 7.33 h depending on the contract.
HOURS_TO_DAYS = [
    (0.00, 0.0, "Aucune heure"),
    (3.50, 0.5, "Demi-journée, contrat 7 h"),
    (3.67, 0.5, "Demi-journée, contrat 7,33 h"),
    (7.00, 1.0, "Journée, contrat 7 h"),
    (7.33, 1.0, "Journée, contrat 7,33 h"),
]
FALLBACK_HOURS_PER_DAY = 7  # only for hour values missing from HOURS_TO_DAYS

TYPE_WORKED = "Travail"
TYPE_ABSENCE = "Absence"

MONTHS_FR = {
    "janvier": 1, "février": 2, "fevrier": 2, "mars": 3, "avril": 4,
    "mai": 5, "juin": 6, "juillet": 7, "août": 8, "aout": 8,
    "septembre": 9, "octobre": 10, "novembre": 11, "décembre": 12,
    "decembre": 12,
}


# ------------------------------------------------------------------
# Parsing
# ------------------------------------------------------------------

def parse_date(text):
    """Accepts '1 janvier 2026', '01/01/2026' and '2026-01-01'."""
    text = (text or "").strip()
    match = re.fullmatch(r"(\d{1,2})\s+(\S+)\s+(\d{4})", text)
    if match and match.group(2).lower() in MONTHS_FR:
        return date(int(match.group(3)), MONTHS_FR[match.group(2).lower()], int(match.group(1)))
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Date non reconnue : {text!r}")


def parse_hours(text):
    """'7,00' -> 7.0 ; '' -> 0.0"""
    text = (text or "").strip().replace(" ", "").replace(" ", "")
    if not text:
        return 0.0
    return round(float(text.replace(",", ".")), 2)


def read_export(csv_path):
    """Returns the rows of the Replicon CSV as dicts keyed by header."""
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        sample = f.read(4096)
        f.seek(0)
        delimiter = ";" if sample.count(";") > sample.count(",") else ","
        reader = csv.DictReader(f, delimiter=delimiter)
        headers = [h.strip() for h in (reader.fieldnames or [])]
        reader.fieldnames = headers
        missing = [c for c in REQUIRED if c not in headers]
        if missing:
            raise ValueError("Colonnes absentes de l'export : " + ", ".join(missing))
        return [{k: (v or "").strip() for k, v in row.items() if k} for row in reader]


def combine_exports(csv_paths, out_path):
    """Joins Replicon exports of consecutive periods into one CSV.

    Keeps the first file's encoding (with or without BOM), delimiter and
    column order; a column missing from one file is left empty there.
    Returns the number of data rows written."""
    if not csv_paths:
        raise ValueError("aucun export à réunir")
    with open(csv_paths[0], "rb") as f:
        bom = f.read(3) == b"\xef\xbb\xbf"
    headers, delimiter, all_rows = [], ",", []
    for index, path in enumerate(csv_paths):
        with open(path, encoding="utf-8-sig", newline="") as f:
            sample = f.read(4096)
            f.seek(0)
            sep = ";" if sample.count(";") > sample.count(",") else ","
            reader = csv.DictReader(f, delimiter=sep)
            names = [h.strip() for h in (reader.fieldnames or [])]
            reader.fieldnames = names
            if index == 0:
                delimiter = sep
            headers += [h for h in names if h and h not in headers]
            all_rows += [row for row in reader]
    tmp = out_path + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig" if bom else "utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=headers, delimiter=delimiter,
                                extrasaction="ignore", restval="")
        writer.writeheader()
        writer.writerows(all_rows)
    os.replace(tmp, out_path)
    return len(all_rows)


# ------------------------------------------------------------------
# Transformation
# ------------------------------------------------------------------

def transform(rows):
    """Returns (entries, projects).

    entries: list of dicts Ressource, Date, Type, Code, Nom, Heures, Commentaire
    projects: OrderedDict code -> dict Code, Nom, Description,
              Type de saisie, Chef de projet
    """
    entries = []
    projects = {}

    for row in rows:
        code = row.get(COL_PROJECT_CODE, "")
        absence = row.get(COL_ABSENCE, "")
        comment = row.get(COL_COMMENT, "")
        worked = parse_hours(row.get(COL_WORKED))
        off = parse_hours(row.get(COL_OFF))

        if code and row.get(COL_ACTIVITY) == STANDARD_ACTIVITY and (worked > 0 or comment):
            kind, name, hours = TYPE_WORKED, row.get(COL_PROJECT_NAME, ""), worked
        elif absence and off > 0:
            kind, name, hours, code = TYPE_ABSENCE, absence, off, ""
        else:
            continue

        entries.append({
            "Ressource": row.get(COL_USER, ""),
            "Date": parse_date(row[COL_DATE]),
            "Type": kind,
            "Code": code,
            "Nom": name,
            "Heures": hours,
            "Commentaire": comment,
        })

        if code and code not in projects:
            projects[code] = {
                "Code": code,
                "Nom": row.get(COL_PROJECT_NAME, ""),
                "Description": row.get(COL_PROJECT_DESC, ""),
                "Type de saisie": row.get(COL_ENTRY_TYPE, ""),
                "Chef de projet": row.get(COL_MANAGER, ""),
            }

    entries.sort(key=lambda e: (e["Ressource"].lower(), e["Date"],
                                e["Type"] != TYPE_WORKED, e["Code"], e["Nom"]))
    ordered = OrderedDict(sorted(projects.items(), key=lambda kv: kv[1]["Nom"].lower()))
    return entries, ordered


def unknown_hours(entries):
    """Hour values that are not in the conversion table."""
    known = {hours for hours, _, _ in HOURS_TO_DAYS}
    return sorted({e["Heures"] for e in entries} - known)


# ------------------------------------------------------------------
# Excel output
# ------------------------------------------------------------------

FONT = Font(name="Arial", size=10)
INPUT_FONT = Font(name="Arial", size=10, color="0000FF")  # editable values
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
TOTAL_FONT = Font(name="Arial", size=10, bold=True)
STYLE = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
AUTHOR = "Replicon Export"


def _write_table(ws, name, headers, rows, widths, formats=None, formulas=None,
                 totals=None):
    """Writes headers + rows from A1 and turns the range into an Excel table.

    formulas: {header: template}; '{t}' in the template is replaced by the
    table name, so formulas use structured references to the current row.
    totals: headers to sum in the table's total row (labelled "Total" in the
    first column). The total uses SUBTOTAL, so it follows the table filters.
    """
    formats = formats or {}
    formulas = formulas or {}
    totals = totals or []
    ws.append(headers)
    for values in rows:
        ws.append([formulas[h].format(t=name) if h in formulas else values.get(h)
                   for h in headers])

    last_row = max(ws.max_row, 2)  # a table needs at least one data row
    if totals:
        total_row = last_row + 1
        ws.cell(row=total_row, column=1, value="Total")
        for col, header in enumerate(headers, start=1):
            if header in totals:
                ws.cell(row=total_row, column=col,
                        value=f"=SUBTOTAL(109,{name}[{header}])")
    end_row = last_row + (1 if totals else 0)

    for col, header in enumerate(headers, start=1):
        letter = ws.cell(row=1, column=col).column_letter
        ws.column_dimensions[letter].width = widths.get(header, 14)
        ws.cell(row=1, column=col).font = HEADER_FONT
        for r in range(2, end_row + 1):
            cell = ws.cell(row=r, column=col)
            cell.font = TOTAL_FONT if totals and r == end_row else FONT
            if header in formats:
                cell.number_format = formats[header]

    ref = f"A1:{ws.cell(row=1, column=len(headers)).column_letter}{end_row}"
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = STYLE
    if totals:
        # Excel requires the column names to match the headers, and the
        # filter range to stop above the total row.
        table.totalsRowCount = 1
        table.autoFilter = AutoFilter(
            ref=f"A1:{ws.cell(row=1, column=len(headers)).column_letter}{last_row}")
        for col, header in enumerate(headers, start=1):
            column = TableColumn(id=col, name=header)
            if col == 1:
                column.totalsRowLabel = "Total"
            elif header in totals:
                column.totalsRowFunction = "sum"
            table.tableColumns.append(column)
    ws.add_table(table)
    ws.freeze_panes = "A2"


# Jours: exact match on the rounded hours in the Conversion table, otherwise
# hours divided by the fallback parameter.
JOURS_FORMULA = (
    "=IFERROR("
    "INDEX(Conversion[Jours],MATCH(ROUND({t}[[#This Row],[Heures]],2),Conversion[Heures],0)),"
    "{t}[[#This Row],[Heures]]/HeuresParJour)"
)


def write_workbook(entries, projects, xlsx_path, source_name=""):
    wb = Workbook()

    # ---- Saisies ------------------------------------------------------
    ws = wb.active
    ws.title = "Saisies"
    _write_table(
        ws, "Saisies",
        ["Ressource", "Date", "Semaine", "Type", "Code", "Nom", "Heures", "Jours",
         "Commentaire"],
        entries,
        widths={"Ressource": 24, "Date": 12, "Semaine": 10, "Type": 10, "Code": 12,
                "Nom": 44, "Heures": 9, "Jours": 9, "Commentaire": 50},
        formats={"Date": "dd/mm/yyyy", "Semaine": "0", "Heures": "0.00", "Jours": "0.00"},
        formulas={
            "Semaine": "=_xlfn.ISOWEEKNUM({t}[[#This Row],[Date]])",
            "Jours": JOURS_FORMULA,
        },
        totals=["Jours"],
    )

    # ---- Projets ------------------------------------------------------
    wp = wb.create_sheet("Projets")
    _write_table(
        wp, "Projets",
        ["Code", "Nom", "Description", "Type de saisie", "Chef de projet",
         "Heures totales", "Jours totaux"],
        list(projects.values()),
        widths={"Code": 12, "Nom": 34, "Description": 46, "Type de saisie": 20,
                "Chef de projet": 26, "Heures totales": 15, "Jours totaux": 13},
        formats={"Heures totales": "0.00", "Jours totaux": "0.00"},
        formulas={
            "Heures totales": "=SUMIFS(Saisies[Heures],Saisies[Code],{t}[[#This Row],[Code]])",
            "Jours totaux": "=SUMIFS(Saisies[Jours],Saisies[Code],{t}[[#This Row],[Code]])",
        },
    )

    # ---- Conversion ---------------------------------------------------
    wc = wb.create_sheet("Conversion")
    _write_table(
        wc, "Conversion", ["Heures", "Jours", "Commentaire"],
        [{"Heures": h, "Jours": d, "Commentaire": c} for h, d, c in HOURS_TO_DAYS],
        widths={"Heures": 10, "Jours": 10, "Commentaire": 36},
        formats={"Heures": "0.00", "Jours": "0.00"},
    )
    for r in range(2, len(HOURS_TO_DAYS) + 2):
        wc.cell(row=r, column=1).font = INPUT_FONT
        wc.cell(row=r, column=2).font = INPUT_FONT
    wc["A1"].comment = Comment(
        "Modifiable : ajoutez une ligne pour toute nouvelle valeur d'heures. "
        "Une valeur absente est divisée par « Heures par jour » (Paramètres).", AUTHOR)

    # ---- Paramètres ---------------------------------------------------
    wparam = wb.create_sheet("Paramètres")
    params = [
        {"Clé": "Heures par jour", "Valeur": FALLBACK_HOURS_PER_DAY,
         "Commentaire": "Utilisé seulement pour les heures absentes de la table Conversion"},
        {"Clé": "Fichier source", "Valeur": source_name, "Commentaire": "Export Replicon"},
        {"Clé": "Généré le", "Valeur": datetime.now().replace(microsecond=0),
         "Commentaire": "Date de la transformation"},
    ]
    _write_table(wparam, "Parametres", ["Clé", "Valeur", "Commentaire"], params,
                 widths={"Clé": 18, "Valeur": 34, "Commentaire": 66})
    wparam["B2"].font = INPUT_FONT
    wparam["B2"].comment = Comment(
        "Modifiable : diviseur de secours quand une valeur d'heures n'est pas "
        "dans la table Conversion.", AUTHOR)
    wparam["B4"].number_format = "dd/mm/yyyy hh:mm"
    wparam["B3"].alignment = Alignment(horizontal="left")
    wb.defined_names["HeuresParJour"] = DefinedName(
        "HeuresParJour", attr_text="'Paramètres'!$B$2")

    wb.calculation.fullCalcOnLoad = True  # Excel computes the formulas on open
    wb.save(xlsx_path)
    label_id, tenant_id = _site_label()
    if label_id:
        add_sensitivity_label(xlsx_path, label_id, tenant_id)


# ------------------------------------------------------------------
# Sensitivity label (Microsoft Purview)
# ------------------------------------------------------------------
# Some companies require a label before a file can be edited. A label that
# does not encrypt is only metadata: a docMetadata/LabelInfo.xml part linked
# from the package. Its two IDs come from site.json (sensitivity_label_id,
# sensitivity_tenant_id, detected from the PC's Microsoft Entra registration
# when empty); to find them, label any workbook in Excel and read
# docMetadata/LabelInfo.xml inside the .xlsx (it is a zip file).
# Empty values: no label. Encrypting labels cannot be applied this way.


def _site_label():
    """(label id, tenant id) from site.json, read at each call."""
    try:
        import replicon_site
        SETTINGS = replicon_site.SETTINGS
    except ImportError:
        return "", ""
    label = (SETTINGS.get("sensitivity_label_id") or "").strip("{} ")
    tenant = (SETTINGS.get("sensitivity_tenant_id") or "").strip("{} ")
    return (label, tenant) if label and tenant else ("", "")


SENSITIVITY_METHOD = "Privileged"   # as Excel writes it when the user picks the label

_LABEL_PART = "docMetadata/LabelInfo.xml"
_LABEL_REL_TYPE = "http://schemas.microsoft.com/office/2020/02/relationships/classificationlabels"
_LABEL_CONTENT_TYPE = "application/vnd.ms-office.classificationlabels+xml"


def add_sensitivity_label(xlsx_path, label_id, tenant_id):
    """Adds the label part to a saved .xlsx, as Excel does when you pick it."""
    import zipfile

    label_xml = (
        '<?xml version="1.0" encoding="utf-8" standalone="yes"?>'
        '<clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata">'
        f'<clbl:label id="{{{label_id}}}" enabled="1" method="{SENSITIVITY_METHOD}" '
        f'siteId="{{{tenant_id}}}" contentBits="0" removed="0" />'
        '</clbl:labelList>'
    )
    tmp_path = xlsx_path + ".label.tmp"
    with zipfile.ZipFile(xlsx_path) as src, \
            zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            if item.filename == _LABEL_PART:
                continue  # replaced below
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                if _LABEL_CONTENT_TYPE not in text:
                    text = text.replace(
                        "</Types>",
                        f'<Override PartName="/{_LABEL_PART}" '
                        f'ContentType="{_LABEL_CONTENT_TYPE}"/></Types>')
                data = text.encode("utf-8")
            elif item.filename == "_rels/.rels":
                text = data.decode("utf-8")
                if _LABEL_REL_TYPE not in text:
                    text = text.replace(
                        "</Relationships>",
                        f'<Relationship Id="rIdMipLabel" Type="{_LABEL_REL_TYPE}" '
                        f'Target="{_LABEL_PART}"/></Relationships>')
                data = text.encode("utf-8")
            dst.writestr(item, data)
        dst.writestr(_LABEL_PART, label_xml)
    os.replace(tmp_path, xlsx_path)


def transform_file(csv_path, xlsx_path):
    """Full pipeline. Returns a short summary for the log."""
    rows = read_export(csv_path)
    entries, projects = transform(rows)
    write_workbook(entries, projects, xlsx_path, os.path.basename(csv_path))
    worked = sum(1 for e in entries if e["Type"] == TYPE_WORKED)
    resources = len({e["Ressource"] for e in entries})
    summary = (f"{len(entries)} saisies ({worked} travail, {len(entries) - worked} absence), "
               f"{resources} ressource(s), {len(projects)} projets")
    try:
        import replicon_site
        wanted = bool(replicon_site.SETTINGS.get("sensitivity_label_id"))
    except ImportError:
        wanted = False
    if wanted and not _site_label()[0]:
        summary += (". ATTENTION : étiquette de confidentialité non appliquée (tenant Microsoft "
                    "Entra introuvable : ajoutez sensitivity_tenant_id à la configuration)")
    unknown = unknown_hours(entries)
    if unknown:
        values = ", ".join(f"{h:.2f}".replace(".", ",") for h in unknown)
        summary += (f". ATTENTION : heures absentes de la table Conversion ({values}), "
                    f"converties avec {FALLBACK_HOURS_PER_DAY} h par jour")
    return summary


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage : py replicon_transform.py replicon.csv replicon.xlsx")
        sys.exit(1)
    print(transform_file(sys.argv[1], sys.argv[2]))
