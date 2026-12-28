"""Récriture d'un modèle avant que le moteur ne l'ouvre : ses champs simples deviennent des champs composés.

Les moteurs changent le code de la plupart des champs simples, souvent en « REF ». Word y met alors une erreur à la
prochaine mise à jour. Il enregistre lui-même un champ simple sous la forme d'un champ composé.
"""

import io
import xml.sax
import zipfile
from xml.sax.saxutils import XMLGenerator, escape

from checks import contains


class Preparer(XMLGenerator):
    """Recopie une partie, et y change les champs simples en champs composés.

    Le contrôle du modèle a déjà refusé tout autre préfixe que « w » pour un champ simple.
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


def prepared_parts(docx):
    """Renvoie {partie: contenu récrit} pour chaque partie à préparer."""
    contents = {}
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        for name in archive.namelist():
            if name.endswith(".xml") and contains(archive, name, b"fldSimple"):
                output = io.BytesIO()
                xml.sax.parseString(archive.read(name), Preparer(output))
                contents[name] = output.getvalue()
    return contents
