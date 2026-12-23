"""Préparation d'un modèle : ses champs simples deviennent des champs composés avant que le moteur ne l'ouvre.

Les moteurs changent le code de la plupart des champs simples, souvent en « REF ». Word y met alors une erreur à la
prochaine mise à jour. Il enregistre lui-même un champ simple sous la forme d'un champ composé.
"""

import io
import re
import xml.sax
import zipfile
from xml.sax.saxutils import XMLGenerator, escape

# Dans une partie en UTF-8 ou en UTF-16.
SIMPLE_FIELD = re.compile(rb"f\0?l\0?d\0?S\0?i\0?m\0?p\0?l\0?e")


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
