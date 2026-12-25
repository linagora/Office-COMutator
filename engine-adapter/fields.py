"""Préparation d'un modèle avant que le moteur ne l'ouvre : ses champs simples deviennent des champs composés.

Les moteurs changent le code de la plupart des champs simples, souvent en « REF ». Word y met alors une erreur à la
prochaine mise à jour. Il enregistre lui-même un champ simple sous la forme d'un champ composé.

Donne aussi les dates du corps, que Word met à jour en ouvrant le modèle, et le moteur non. Refuse les champs qu'il met
à jour en créant un document d'après un DOTX.
"""

import io
import re
import xml.sax
import zipfile
from xml.sax.saxutils import XMLGenerator, escape

from checks import DATE_FIELDS, Unsupported, elements, field_type, is_date
from printing import printed_parts

# Dans une partie en UTF-8 ou en UTF-16.
SIMPLE_FIELD = re.compile(rb"f\0?l\0?d\0?S\0?i\0?m\0?p\0?l\0?e")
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


class FieldExpander(XMLGenerator):
    """Recopie une partie, et y remplace chaque champ simple par un champ composé.

    Le contrôle du modèle a déjà refusé tout autre préfixe que « w » pour ces champs.
    """

    def __init__(self, output):
        super().__init__(output, "utf-8", short_empty_elements=True)
        # Pour chaque élément ouvert, les espaces de noms que ses enfants doivent déclarer à sa place.
        self.namespaces = [{}]

    def startElement(self, name, attributes):
        attributes = {**self.namespaces[-1], **attributes}
        if name != "w:fldSimple":
            self.namespaces.append({})
            super().startElement(name, attributes)
            return
        self.namespaces.append({key: value for key, value in attributes.items() if key.startswith("xmlns")})
        code = attributes.pop("w:instr")
        self.write_run("w:fldChar", {"w:fldCharType": "begin", **attributes})
        self.write_run("w:instrText", {"xml:space": "preserve"}, code)
        self.write_run("w:fldChar", {"w:fldCharType": "separate"})

    def endElement(self, name):
        self.namespaces.pop()
        if name == "w:fldSimple":
            self.write_run("w:fldChar", {"w:fldCharType": "end"})
        else:
            super().endElement(name)

    def characters(self, content):
        # Écrit tel quel, un retour chariot serait relu comme un saut de ligne.
        self.ignorableWhitespace(escape(content, {"\r": "&#13;"}))

    def write_run(self, name, attributes, text=""):
        super().startElement("w:r", {})
        super().startElement(name, attributes)
        super().characters(text)
        super().endElement(name)
        super().endElement("w:r")


def expand(part):
    output = io.BytesIO()
    xml.sax.parseString(part, FieldExpander(output))
    return output.getvalue()


def expand_simple_fields(docx):
    """Renvoie {partie: contenu sans champ simple} pour chaque partie qui en a un."""
    contents = {}
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        for name in archive.namelist():
            if name.endswith(".xml") and SIMPLE_FIELD.search(part := archive.read(name)):
                contents[name] = expand(part)
    return contents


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
