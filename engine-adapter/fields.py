"""Dates du corps, que Word met à jour en ouvrant le modèle, et le moteur non.

Refuse aussi les champs que Word met à jour en créant un document d'après un DOTX.
"""

import io
import re
import zipfile

from checks import DATE_FIELDS, Unsupported, elements, field_type, is_date
from printing import printed_parts

# Signes qu'aucune date ne contient, sauf si son format les demande.
NOT_IN_DATES = "{}[]<>«»#$%@_|~=*&"
# Champs dont Word garde le résultat dans un document créé d'après un DOTX, avec les dates qu'il met à jour dans tout
# document. Il change celui des autres, ou n'a pas été interrogé.
KEPT_IN_NEW_DOCUMENTS = DATE_FIELDS | {
    "=",
    "ADVANCE",
    "ASK",
    "BIBLIOGRAPHY",
    "CITATION",
    "DATABASE",
    "EQ",
    "FILESIZE",
    "FORMCHECKBOX",
    "FORMDROPDOWN",
    "FORMTEXT",
    "GOTOBUTTON",
    "HYPERLINK",
    "INCLUDEPICTURE",
    "INCLUDETEXT",
    "INDEX",
    "LINK",
    "LISTNUM",
    "MACROBUTTON",
    "MERGEREC",
    "MERGESEQ",
    "NEXT",
    "PAGE",
    "PAGEREF",
    "SECTION",
    "SECTIONPAGES",
    "SET",
    "SYMBOL",
    "TOA",
    "TOC",
}


def read_fields(docx):
    """Donne, pour chaque partie hors du glossaire, le nom de sa racine et un générateur de ses champs."""
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        for name in printed_parts(archive):
            with archive.open(name) as part:
                content = elements(part)
                root = next(content, [None])[0]
                yield root, (field for element, _, field in content if element == "field")


def check_new_document(dotx):
    """Lève `Unsupported` si Word met à jour un champ de ce modèle quand il crée un document d'après lui."""
    for root, fields in read_fields(dotx):
        for field in fields:
            kind = field_type(field["instr"])
            # Word garde le nombre de pages d'un en-tête ou d'un pied de page. Dans une zone de texte, c'est inconnu.
            is_kept_in_margin = kind == "NUMPAGES" and root in ("hdr", "ftr") and not field["boxed"]
            if kind not in KEPT_IN_NEW_DOCUMENTS and not is_kept_in_margin:
                reason = "un champ que Word met à jour dans un nouveau document, comme CREATEDATE ou REF"
                raise Unsupported(f"le modèle contient {reason}")


def body_dates(docx):
    """Renvoie le résultat enregistré de chaque date où Word chercherait : dans le corps, hors des zones de texte.

    Lève `Unsupported` si l'un d'eux ne dit pas quels textes Word pourrait y trouver.
    """
    dates = [
        field
        for root, fields in read_fields(docx)
        if root == "document"
        for field in fields
        if is_date(field["instr"]) and not field["boxed"]
    ]
    for date in dates:
        # « \@ » et « \* » annoncent un format, et ne s'affichent pas.
        shown = date["result"] + re.sub(r"\\[@*]", "", date["instr"])
        if not date["result"] or {*NOT_IN_DATES} & {*shown}:
            raise Unsupported("le modèle contient une date vide, ou qui contient un signe inhabituel comme { ou _")
    return [date["result"] for date in dates]
