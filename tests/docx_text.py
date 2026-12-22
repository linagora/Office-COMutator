"""Lecture de DOCX pour les tests, avec la seule bibliothèque standard."""

import re
import zipfile
from xml.etree import ElementTree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MARKS = {W + "tab": "\t", W + "br": "\v"}


def parse(path):
    """Vérifie le ZIP, puis analyse chaque partie XML. Renvoie {nom de partie: racine}."""
    with zipfile.ZipFile(path) as package:
        if package.testzip() is not None:
            raise ValueError(f"archive abîmée : {path}")
        return {
            name: ElementTree.fromstring(package.read(name))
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
