"""Texte du corps masqué dans le seul affichage Web.

Avec la sélection, Word ne trouve pas ce texte. Les moteurs, eux, ne connaissent pas ce réglage.
"""

import re
import xml.sax
import zipfile

from checks import OFF, Unsupported, contains, read_parts, targets


class ParagraphReader(xml.sax.ContentHandler):
    """Relève le texte des paragraphes qui en masquent une partie : tout entier, puis sans cette partie."""

    def __init__(self):
        super().__init__()
        # Un paragraphe peut en contenir d'autres, dans une zone de texte.
        self.paragraphs, self.started = [], []
        self.is_hidden = self.is_text = False

    def startElement(self, name, attributes):
        if name == "w:p":
            self.started.append(("", ""))
        elif name in ("w:r", "w:webHidden"):
            self.is_hidden = name == "w:webHidden" and attributes.get("w:val") not in OFF
        self.is_text = name == "w:t" and bool(self.started)

    def characters(self, content):
        if self.is_text:
            whole, shown = self.started[-1]
            self.started[-1] = whole + content, shown if self.is_hidden else shown + content

    def endElement(self, name):
        self.is_text = False
        if name == "w:p":
            whole, shown = self.started.pop()
            if whole != shown:
                self.paragraphs.append((whole, shown))


def read_web_hidden(docx):
    """Renvoie les paragraphes du corps que relève `ParagraphReader`. Lève `Unsupported` si un style masque du texte."""
    reader = ParagraphReader()
    with zipfile.ZipFile(docx) as archive:
        parts = read_parts(archive, ".rels")
        body = targets(parts, "")["officeDocument"]
        styles = targets(parts, body).get("styles")
        if styles in archive.namelist() and contains(archive, styles, b"webHidden"):
            raise Unsupported("un style du modèle masque du texte dans l'affichage Web, où Word ne le trouve pas")
        # Lire tout le XML d'un long document prend du temps.
        if contains(archive, body, b"webHidden"):
            with archive.open(body) as part:
                xml.sax.parse(part, reader)
    return reader.paragraphs


def check_web_hidden(paragraphs, find):
    """Lève `Unsupported` si le texte cherché est masqué dans l'un de ces paragraphes, même en partie."""
    pattern = re.compile("".join(f"[{re.escape(characters)}]" for characters in find))
    if any(len(pattern.findall(whole)) != len(pattern.findall(shown)) for whole, shown in paragraphs):
        raise Unsupported("un repère est masqué dans l'affichage Web : avec la sélection, Word ne le trouve pas")
