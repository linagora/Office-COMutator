"""Symboles et polices des SmartArt, des graphiques et des formules, dont les moteurs ne donnent pas le texte."""

import io
import xml.sax
import zipfile
from collections import defaultdict

from checks import OFF, Unsupported
from fonts import SYMBOL_FONTS, is_private, is_symbol
from printing import read_printed_parts

LOST = (
    "le modèle contient un symbole, ou une police de symboles, que le moteur perd dans un graphique, un SmartArt ou "
    "une formule"
)


class DrawingReader(xml.sax.ContentHandler):
    """Relève dans `printed` les caractères de chaque police écrite à côté d'un texte ou d'une puce.

    Lève `Unsupported` devant un symbole que les moteurs perdraient jusque dans le DOCX. S'ils ne le dessinent mal que
    dans un PDF, `refusal` dit pourquoi.
    """

    def __init__(self):
        super().__init__()
        self.printed, self.refusal = defaultdict(set), ""

    def startDocument(self):
        self.parents = [""]
        # Réglages d'un texte, de son paragraphe et de son style de liste. Word prend le premier qu'il y trouve.
        self.run, self.paragraph, self.style = {}, {}, {}

    def startElement(self, name, attributes):
        parent, font = self.parents[-1], attributes.get("typeface", "")
        self.parents.append(name)
        match name:
            case "a:bodyPr":
                self.style = {}
            case "a:p":
                self.paragraph = {}
            case "a:r" | "a:fld" | "m:r":
                self.run = {}
            case "a:rPr" | "a:defRPr" if "cap" in attributes:
                self.settings(name)["cap"] = attributes["cap"]
            case "a:latin" | "a:sym" | "a:buFont":
                self.settings(parent)[name] = {font}
                # Dans un graphique, un paragraphe sans texte donne aussi sa police aux légendes et aux axes.
                is_lost = name == "a:sym" or "a:lstStyle" in self.parents
                if parent == "a:defRPr" and is_lost and font.lower() in SYMBOL_FONTS:
                    raise Unsupported(LOST)
            case "a:buChar":
                bullet = {"a:latin": self.settings(parent).get("a:buFont", set())}
                kept, lost = ({}, bullet) if "a:lstStyle" in self.parents else (bullet, {})
                self.read(attributes.get("char", ""), kept, lost)
            case "w:rFonts":
                self.run["a:latin"] = {attributes[slot] for slot in ("w:ascii", "w:hAnsi") if slot in attributes}
            case "w:caps" | "w:smallCaps" if attributes.get("w:val") not in OFF:
                self.run["cap"] = "all"
            case "w:sym" if parent == "m:r":
                raise Unsupported(LOST)

    def endElement(self, name):
        self.parents.pop()

    def characters(self, content):
        if self.parents[-1] in ("a:t", "m:t"):
            self.read(content, self.paragraph | self.run, self.style)

    def settings(self, name):
        """Renvoie les réglages que change cet élément : ceux du texte, du paragraphe ou du style de liste."""
        if name == "a:rPr":
            return self.run
        return self.style if "a:lstStyle" in self.parents else self.paragraph

    def read(self, text, kept, lost):
        """Contrôle un texte, d'après ses réglages que les moteurs gardent et ceux qu'ils perdent."""
        characters, settings = set(text), lost | kept
        in_engine, latin = kept.get("a:latin", set()), settings.get("a:latin", set())
        for character in characters:
            # Word dessine un caractère privé dans la police de `a:sym`, que les moteurs effacent.
            in_word = settings.get("a:sym", latin) if is_private(character) else latin
            if in_word != in_engine and any(is_symbol(font.lower(), character) for font in in_word):
                raise Unsupported(LOST)
        # « +mn-lt » désigne une police du thème.
        named = {font for font in in_engine if font and not font.startswith("+")}
        if not named and any(map(is_private, characters)):
            self.refusal = "PDF d'un symbole en police de texte, que le moteur ne sait pas dessiner"
        if settings.get("cap", "none") != "none" and SYMBOL_FONTS & set(map(str.lower, named)) and text != text.upper():
            self.refusal = "PDF d'un symbole en majuscules, que le moteur remplace par un autre"
        for font in named:
            self.printed[font] |= characters


def read_drawings(docx):
    """Renvoie ce que `DrawingReader` relève dans un modèle. Lève `Unsupported` si le moteur y perdrait un symbole.

    `is_sound_docx` a déjà refusé un modèle dont le XML serait dangereux à lire, ou aux préfixes inhabituels.
    """
    reader = DrawingReader()
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        read_printed_parts(archive, rb"<(a:p|m:r)\b", reader)
    return reader
