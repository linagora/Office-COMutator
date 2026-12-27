"""Contrôle d'un `.doc`, un modèle dans l'ancien format de Word (97 à 2003), que le moteur convertit d'abord en DOCX.

La conversion perd sans le dire ce qu'elle ne sait pas rendre, et les contrôles d'un DOCX ne peuvent pas le voir. Ce
module lit donc aussi l'original, sans le moteur : il refuse les contenus que le DOCX ne montrerait pas, puis compare le
texte, les cellules de tableau et les images des deux. L'original peut être abîmé ou piégé : aucune lecture n'est
récursive, ni ne dépasse la taille du fichier.
"""

import re
import struct
import xml.sax
import zipfile
from collections import Counter
from itertools import pairwise

from checks import UNSUPPORTED, XML_START, Unsupported
from printing import read_printed_parts

SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
# Flux du texte. Un classeur, ou un DOCX chiffré, est dans un fichier du même genre, mais sans lui.
MAIN_STREAM = "WordDocument"
# Premiers octets d'autres contenus que Word ouvre aussi quand ils sont nommés en .doc.
OTHER_FORMATS = {
    re.compile(rb"\{\\rtf"): "est au format RTF",
    re.compile(rb"[\x9b\xdb]\xa5"): "est dans un format d'avant Word 97",
    XML_START: "est une page HTML ou un fichier XML",
}

# Au-delà, le numéro d'un secteur annonce la fin d'une chaîne ou une place libre.
LAST_SECTOR = 0xFFFFFFFA
# Un flux plus petit est rangé dans celui de la racine, par secteurs de 64 octets.
SMALLEST_STREAM, SMALL_SECTOR = 4096, 64
# Seuls octets que Word traduit dans un texte à un octet par caractère, dont « € » et « Ž » ne font pas partie.
LATIN = {code: bytes([code]).decode("cp1252") for code in (*range(0x82, 0x8D), *range(0x91, 0x9D), 0x9F)}

# Tables des réglages et des morceaux du texte, puis de la place de contenus que la conversion perd.
SETTINGS_TABLE, TEXT_TABLE = 31, 33
LOST_TABLES = {54: "subDoc", 138: "customXml", 166: "moveFrom"}
# Tables des champs : corps, en-têtes, notes, commentaires, notes de fin, zones de texte, celles des en-têtes.
FIELD_TABLES = (16, 17, 18, 19, 48, 57, 59)
# Champ que Word met toujours autour d'une zone de dessin, et verrouille. C'est ce dessin que la conversion peut perdre.
DRAWING_FIELD = 95
# Champ qui montre une propriété du document. La conversion perd celles qu'on lui a ajoutées.
PROPERTY_FIELD = re.compile(r"\x13\s*DOCPROPERTY\b", re.IGNORECASE)

# Marque de l'ancien format qui tient la place de chacun de ces éléments d'un DOCX.
MARKS = {
    "w:sym": "(",
    **dict.fromkeys(("w:tc", "w:tr"), "\x07"),
    **dict.fromkeys(("w:pict", "w:object"), "\x01"),
    **dict.fromkeys(("w:footnoteReference", "w:footnoteRef", "w:endnoteReference", "w:endnoteRef"), "\x02"),
    **dict.fromkeys(("w:commentReference", "w:annotationRef"), "\x05"),
}
FIELD_MARKS = {"begin": "\x13", "separate": "\x14", "end": "\x15"}
# Fin de paragraphe, de page ou de colonne, et traits qui séparent les notes : le compte de ces marques n'est pas
# comparé. Un dessin en a deux, selon qu'il est dans le texte ou flottant.
IGNORED = {**dict.fromkeys(b"\r\f\x0e\x03\x04"), 8: "\x01"}
# Tout autre caractère est du texte.
CONTENTS = {
    "\x01": "une image ou un autre dessin",
    "\x07": "une cellule de tableau",
    "\x1e": "un trait d'union insécable",
    "\x1f": "un trait d'union conditionnel",
}


def is_old_format(content):
    return content.startswith(SIGNATURE) and MAIN_STREAM.encode("utf-16-le") in content


def refuse(reasons):
    """Lève `Unsupported` pour la première raison qui se vérifie."""
    for reason, is_true in reasons.items():
        if is_true:
            raise Unsupported(f"le modèle {reason}")


def refuse_other_formats(content):
    refuse({reason: start.match(content) for start, reason in OTHER_FORMATS.items()})


def read_original(content):
    """Renvoie tout le texte d'un `.doc`, avec ses marques, ou `None` s'il est illisible.

    Lève `Unsupported` s'il contient ce que la conversion perdrait sans que le texte le montre.
    """
    try:
        file = CompoundFile(content)
        document = file.stream(MAIN_STREAM)
        identity, flags = struct.unpack_from("<H8xH", document)
        refuse(
            {
                "est dans un format d'avant Word 97": identity == 0xA5DC,
                "est protégé par un mot de passe": flags & 0x0900,
                "est un modèle de l'ancien format, un .dot": flags & 0x0003,
                "contient des macros": "Macros" in file.names,
            }
        )
        tables = Tables(document, file.stream("1Table" if flags & 0x0200 else "0Table"))
        settings = struct.unpack_from("<I", tables[SETTINGS_TABLE], 4)[0]
        lost = {
            "trackRevisions": settings & 0x8000,
            "documentProtection": settings & 0x4210_0000,
            **{name: tables[number] for number, name in LOST_TABLES.items()},
        }
        refuse({f"contient {UNSUPPORTED[name]}": is_there for name, is_there in lost.items()})
        refuse({"contient un champ verrouillé": any(has_locked_field(tables[number]) for number in FIELD_TABLES)})
        text = read_text(document, tables[TEXT_TABLE])
        lost_property = "contient un champ DOCPROPERTY, dont la conversion perdrait la propriété"
        refuse({lost_property: PROPERTY_FIELD.search(text)})
        return text
    except Unsupported:
        raise
    except Exception:  # Signature, secteur, flux, table ou texte faux : tout échec de lecture se vaut.
        return None


class CompoundFile:
    """Un fichier OLE, qui contient des dossiers et des flux, rangés par secteurs comme sur un disque."""

    def __init__(self, content):
        shift, directory, self.small_table, table = struct.unpack_from("<30xH16xI8xI4xI", content)
        self.sector = {9: 512, 12: 4096}[shift]
        self.sectors = memoryview(content)[self.sector :]
        # Le suivant de chaque secteur est donné par une table, faite elle-même de secteurs. L'en-tête nomme les
        # premiers, et une chaîne, les autres.
        numbers = [*integers(content[76:512])]
        needed = len(content) // self.sector * 4 // self.sector + 1
        while table < LAST_SECTOR and len(numbers) < needed:
            *others, table = integers(sector_of(self.sectors, table, self.sector))
            if not others:
                raise ValueError("Secteur tronqué.")
            numbers += others
        self.next = integers(b"".join(sector_of(self.sectors, number, self.sector) for number in numbers[:needed]))
        entries = struct.iter_unpack("<64sHBx3I36xII4x", self.read(directory))
        self.entries = [(name.decode("utf-16-le", "replace").partition("\0")[0], *entry) for name, *entry in entries]
        self.names = {name for name, *_ in self.entries}

    def read(self, start):
        return follow(start, self.next, self.sectors, self.sector)

    def stream(self, name):
        """Renvoie un flux du dossier racine."""
        _, _, _, _, _, child, root, _ = self.entries[0]
        waiting, seen = [child], set()
        while waiting:
            number = waiting.pop()
            if number < len(self.entries) and number not in seen:
                seen.add(number)
                found, _, _, left, right, _, start, size = self.entries[number]
                if found == name:
                    break
                waiting += left, right
        else:
            raise KeyError(name)
        if size < SMALLEST_STREAM:
            content = follow(start, integers(self.read(self.small_table)), self.read(root), SMALL_SECTOR)
        else:
            content = self.read(start)
        if len(content) < size:
            raise ValueError("Flux tronqué.")
        return content[:size]


def integers(content):
    return memoryview(content).cast("I")


def sector_of(sectors, number, size):
    return sectors[number * size : (number + 1) * size]


def follow(number, following, sectors, size):
    """Rassemble les secteurs d'une chaîne. `following` donne le suivant de chacun."""
    found = []
    while number < LAST_SECTOR:
        if len(found) * size > len(sectors):
            raise ValueError("Chaîne qui se mord la queue.")
        found.append(sector_of(sectors, number, size))
        number = following[number]
    return b"".join(found)


class Tables:
    """Les tables d'un document, dont le début de son flux donne la place par numéro. Une table absente est vide."""

    def __init__(self, document, stream):
        self.document, self.stream = document, stream
        self.count = struct.unpack_from("<H", document, 152)[0]

    def __getitem__(self, number):
        start, size = struct.unpack_from("<II", self.document, 154 + 8 * number) if number < self.count else (0, 0)
        return self.stream[start : start + size]


def has_locked_field(table):
    """Dit si un champ est verrouillé, ce que la conversion oublie."""
    # Des positions de 4 octets, puis 2 octets par marque : son genre, puis celui du champ ou, à la fin, son état.
    marks, kinds = table[len(table) - (len(table) - 4) // 6 * 2 :], []
    for mark, detail in zip(marks[::2], marks[1::2]):
        if mark & 0x1F == 0x13:
            kinds.append(detail)
        elif mark & 0x1F == 0x15 and kinds.pop() != DRAWING_FIELD and detail & 0x10:
            return True
    return False


def read_text(document, table):
    """Rassemble les morceaux du texte, dans l'ordre que donne leur table."""
    place = 0
    while table[place] == 1:
        # Une mise en forme, que des morceaux désignent.
        place += 3 + struct.unpack_from("<H", table, place + 1)[0]
    count = (struct.unpack_from("<I", table, place + 1)[0] - 4) // 12
    limits = struct.unpack_from(f"<{count + 1}I", table, place + 5)
    # Pas seulement la dernière position : des morceaux peuvent donner mille fois le même texte, puis revenir au début.
    if max(limits) > len(document):
        raise ValueError("Plus de texte que le fichier n'en contient.")
    text = []
    for (start, end), (address, changes) in zip(
        pairwise(limits), struct.iter_unpack("<2xIH", table[place + 9 + 4 * count :][: 8 * count]), strict=True
    ):
        refuse({"contient des mises en forme d'un enregistrement rapide": changes})
        is_latin = address & 0x4000_0000
        address, size = ((address ^ is_latin) // 2, end - start) if is_latin else (address, 2 * (end - start))
        piece = document[address : address + size]
        if len(piece) != size:
            raise ValueError("Morceau hors du fichier.")
        text.append(piece.decode("latin-1").translate(LATIN) if is_latin else piece.decode("utf-16-le", "replace"))
    return "".join(text)


class ShownText(xml.sax.ContentHandler):
    """Rassemble le texte d'un DOCX, avec les marques de l'ancien format."""

    def __init__(self):
        super().__init__()
        self.found, self.is_text, self.empty_frames = [], False, 0
        self.open_tables, self.has_nested_table = 0, False

    def startElement(self, name, attributes):
        self.is_text = name in ("w:t", "w:delText")
        if name == "w:tbl":
            self.open_tables += 1
            self.has_nested_table |= self.open_tables > 1
        elif name in MARKS:
            self.found.append(MARKS[name])
        elif name == "w:fldChar":
            self.found.append(FIELD_MARKS[attributes["w:fldCharType"]])
        elif name == "w:tab" and not attributes:
            self.found.append("\t")
        elif name == "w:br" and attributes.get("w:type", "textWrapping") == "textWrapping":
            self.found.append("\v")
        elif name == "v:shape" and attributes.get("type") == "#_x0000_t75":
            # Le cadre d'une image. Le convertisseur l'écrit même quand il n'a pas pu lire l'image.
            self.empty_frames += 1
        elif name == "v:imagedata" and "r:id" in attributes:
            self.empty_frames -= 1

    def endElement(self, name):
        self.is_text = False
        self.open_tables -= name == "w:tbl"

    def characters(self, content):
        if self.is_text:
            self.found.append(content)


def count_shown(text):
    """Compte chaque caractère affiché, donc sans le code des champs."""
    counts, codes, hidden = Counter(), [], 0
    for match in re.finditer("[\x13-\x15]|[^\x13-\x15]+", text):
        match match[0]:
            case "\x13":
                codes.append(True)
                hidden += 1
            case "\x14" if codes and codes[-1]:
                codes[-1] = False
                hidden -= 1
            case "\x15" if codes:
                hidden -= codes.pop()
            case shown if not hidden:
                counts.update(shown)
    return counts


def check_conversion(text, docx):
    """Lève `Unsupported` si le DOCX ne montre pas exactement le texte, les cellules et les images de l'original."""
    reader = ShownText()
    with zipfile.ZipFile(docx) as archive:
        read_printed_parts(archive, rb"<w:p\b", reader)
    original, converted = count_shown(text.translate(IGNORED)), count_shown("".join(reader.found))
    converted["\x01"] -= reader.empty_frames
    # L'ancien format n'y marque pas la fin d'une cellule, mais d'un paragraphe.
    refuse({"contient un tableau dans un tableau": reader.has_nested_table and converted["\x07"] > original["\x07"]})
    for counts, verb in ((original - converted, "perdrait"), (converted - original, "y ajouterait")):
        if counts:
            contents = " et ".join(sorted({CONTENTS.get(character, "du texte") for character in counts}))
            raise Unsupported(f"la conversion du modèle en DOCX {verb} {contents}")
