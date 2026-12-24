"""Lecture de DOCX pour les tests et pour scripts/try-templates.sh, avec la seule bibliothèque standard."""

import posixpath
import re
import zipfile
from xml.etree import ElementTree

# Espace de noms du texte dans un DOCX ordinaire, et dans un « Document Word Open XML strict ».
TRANSITIONAL = b"http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT = b"http://purl.oclc.org/ooxml/wordprocessingml/main"
W = f"{{{TRANSITIONAL.decode()}}}"
MARKS = {W + "tab": "\t", W + "br": "\v"}


def parse(path):
    """Vérifie le ZIP, puis analyse chaque partie XML. Renvoie {nom de partie: racine}."""
    with zipfile.ZipFile(path) as package:
        if package.testzip() is not None:
            raise ValueError(f"archive abîmée : {path}")
        return {
            name: ElementTree.fromstring(package.read(name).replace(STRICT, TRANSITIONAL))
            for name in package.namelist()
            if name.endswith((".xml", ".rels"))
        }


def paragraph_text(paragraph):
    """Texte propre au paragraphe, sans celui des paragraphes imbriqués (zones de texte)."""
    text = ""
    for child in paragraph:
        if child.tag == W + "t":
            text += child.text or ""
        elif child.tag in MARKS:
            text += MARKS[child.tag]
        elif child.tag not in (W + "p", W + "pPr"):
            text += paragraph_text(child)
    return text


def texts(path):
    """Renvoie {partie: [texte de chaque paragraphe non vide]} pour le corps, les en-têtes, les pieds et les notes."""
    found = {
        name: [text for text in map(paragraph_text, root.iter(W + "p")) if text]
        for name, root in parse(path).items()
        if re.fullmatch(r"word/(document|header\d*|footer\d*|footnotes\d*)\.xml", name)
    }
    return {name: lines for name, lines in found.items() if lines}


def linked_parts(package, part, kind):
    folder, name = posixpath.split(part)
    for relation in ElementTree.fromstring(package.read(f"{folder}/_rels/{name}.rels")):
        if relation.get("Type").endswith(f"/{kind}"):
            yield posixpath.normpath(posixpath.join("/", folder, relation.get("Target"))).lstrip("/")


def xml_data(path):
    """Renvoie le contenu exact de chaque donnée XML du document, avec celui de sa fiche.

    Triés, car les moteurs changent l'ordre des liens. Il est sans effet : une donnée se désigne par sa fiche.
    """
    with zipfile.ZipFile(path) as package:
        return sorted(
            (package.read(data), package.read(properties))
            for data in linked_parts(package, "word/document.xml", "customXml")
            for properties in linked_parts(package, data, "customXmlProps")
        )
