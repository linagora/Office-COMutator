"""Préparation d'un modèle avant que le moteur ne l'ouvre : ses champs simples deviennent des champs composés.

Les moteurs changent le code de la plupart des champs simples, souvent en « REF ». Word y met alors une erreur à la
prochaine mise à jour. Il enregistre lui-même un champ simple sous la forme d'un champ composé.

Donne aussi les dates du corps, que Word met à jour en ouvrant le modèle, et le moteur non.
"""

import io
import re
import xml.sax
import zipfile
from xml.sax.saxutils import XMLGenerator, escape

from checks import Unsupported, elements, is_date

# Dans une partie en UTF-8 ou en UTF-16.
SIMPLE_FIELD = re.compile(rb"f\0?l\0?d\0?S\0?i\0?m\0?p\0?l\0?e")
# Signes qu'aucune date ne contient, sauf si son format les demande.
NOT_IN_DATES = "{}[]<>«»#$%@_|~=*&"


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
    """Renvoie le même DOCX, sans aucun champ simple."""
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        parts = [part for part in archive.infolist() if part.filename.endswith(".xml")]
        concerned = {part.filename for part in parts if SIMPLE_FIELD.search(archive.read(part))}
        if not concerned:
            return docx
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w") as expanded:
            for part in archive.infolist():
                content = archive.read(part)
                if part.filename in concerned:
                    content = expand(content)
                expanded.writestr(part.filename, content, part.compress_type)
    return output.getvalue()


def body_dates(docx):
    """Renvoie le résultat enregistré de chaque date où Word chercherait : dans le corps, hors des zones de texte.

    Lève `Unsupported` si l'un d'eux ne dit pas quels textes Word pourrait y trouver.
    """
    dates = []
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        for name in archive.namelist():
            if name.endswith(".xml"):
                with archive.open(name) as part:
                    content = elements(part)
                    if next(content, [None])[0] == "document":
                        fields = [field for element, _, field in content if element == "field"]
                        dates += [field for field in fields if is_date(field["instr"]) and not field["boxed"]]
    for date in dates:
        # « \@ » et « \* » annoncent un format, et ne s'affichent pas.
        shown = date["result"] + re.sub(r"\\[@*]", "", date["instr"])
        if not date["result"] or {*NOT_IN_DATES} & {*shown}:
            raise Unsupported("le modèle contient une date vide, ou qui contient un signe inhabituel comme { ou _")
    return [date["result"] for date in dates]
