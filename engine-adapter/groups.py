"""Texte des groupes de dessins, que les moteurs impriment sans le donner aux scripts.

Pour contrôler ses symboles et ses polices avant un PDF, il est recopié dans un DOCX dont il est le seul texte.
"""

import io
import xml.sax
import zipfile
from xml.sax.saxutils import XMLGenerator, quoteattr

from checks import read_parts, targets
from parts import with_parts
from printing import printed_parts

# Un groupe de dessins, une zone de dessin et un groupe d'un ancien format, dont les moteurs acceptent tout préfixe.
GROUPS = {"wgp", "wpc", "group"}
TEXT_BOX = "w:txbxContent"


class GroupReader(xml.sax.ContentHandler):
    """Recopie le contenu de chaque zone de texte placée dans un groupe, l'une après l'autre même si l'une est dans
    l'autre."""

    def __init__(self):
        super().__init__()
        self.namespaces, self.parents, self.copies, self.texts = {}, [], [], []

    def startElement(self, name, attributes):
        self.namespaces |= {key: value for key, value in attributes.items() if key.startswith("xmlns:")}
        self.parents.append(name.rpartition(":")[2])
        if self.is_grouped_box(name):
            self.texts.append(io.StringIO())
            self.copies.append(XMLGenerator(self.texts[-1]))
        elif self.copies:
            self.copies[-1].startElement(name, attributes)

    def endElement(self, name):
        if self.is_grouped_box(name):
            self.copies.pop()
        elif self.copies:
            self.copies[-1].endElement(name)
        self.parents.pop()

    def characters(self, content):
        if self.copies:
            self.copies[-1].characters(content)

    def is_grouped_box(self, name):
        return name == TEXT_BOX and not GROUPS.isdisjoint(self.parents)


def grouped_text(docx):
    """Renvoie un DOCX dont le seul texte est celui des groupes de dessins, ou `None` s'ils n'en ont pas.

    `is_sound_docx` a déjà refusé un modèle dont le XML serait dangereux à lire.
    """
    reader = GroupReader()
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        body = targets(read_parts(archive, ".rels"), "")["officeDocument"]
        for name in printed_parts(archive):
            part = archive.read(name)
            # Lire tout le XML d'un long document prend du temps. Une partie en UTF-16 a un octet nul par lettre.
            if b"txbxContent" in part.replace(b"\0", b""):
                xml.sax.parseString(part, reader)
    if not reader.texts:
        return None
    namespaces = " ".join(f"{name}={quoteattr(value)}" for name, value in reader.namespaces.items())
    text = "".join(text.getvalue() for text in reader.texts)
    return with_parts(docx, {body: f"<w:document {namespaces}><w:body>{text}</w:body></w:document>"})
