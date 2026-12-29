"""Polices d'un PDF : corrige le nombre de caractères que chacune annonce.

La table des caractères (`cmap`) qu'écrivent les deux moteurs annonce toujours 256 entrées, quel que soit leur vrai
nombre. Le lecteur de PDF de Windows écarte alors la police, et met Arial à la place. Le défaut leur est signalé : voir
docs/findings.md. Une fois qu'ils l'auront corrigé, ce module ne changera plus aucun PDF.

Cette table ne sert pas à lire un PDF : elle n'annonce donc plus aucune entrée. Avec leur vrai nombre, macOS prendrait
un autre caractère pour l'espace, et ne séparerait plus les mots d'un texte copié.
"""

import itertools
import re
import struct
import zlib

# Formes qu'écrivent les deux moteurs : la fin d'un PDF, la table qui donne la place de chaque objet, la description
# d'une police et le fichier de cette police.
END = re.compile(rb"\nstartxref\n(?P<table>\d+)\n%%EOF\n$")
TABLE = re.compile(rb"(\d+ 0 obj\n<<\n[^<>]*\n/Length )\d+(\n[^<>]*\n/W \[ 1 )(?P<width>\d)( 2 \]\n>>\nstream\r\n)")
DESCRIPTION = re.compile(rb"\d+ 0 obj\n<<\n[^<>]*\n/FontFile2 (?P<file>\d+) 0 R\n[^<>]*\n/Type /FontDescriptor\n>>\n")
FILE = re.compile(
    rb"\d+ 0 obj\n<<\n/Filter \[ /FlateDecode \]\n/Length (?P<size>\d+) 0 R\n/Length1 \d+\n>>\nstream\r\n"
)
STREAM_END = b"\nendstream\nendobj\n"


def correct_pdf(pdf):
    """Renvoie ce PDF, où aucune police n'annonce un nombre faux de caractères. Déjà juste, il revient tel quel.

    Échoue si le PDF, ou l'une de ses polices, n'a pas la forme qu'écrivent les moteurs.
    """
    table = TABLE.match(pdf, int(END.search(pdf, len(pdf) - 100)["table"]))
    rows, width = zlib.decompress(pdf[table.end() :]), int(table["width"])
    # Une ligne par objet : un octet qui dit s'il existe, sa place, et deux octets pour sa version. L'objet 0 n'existe
    # pas. Les autres doivent se suivre dans l'ordre jusqu'à cette table, sans quoi il en manquerait à la fin.
    _, *places = [int.from_bytes(rows[row + 1 : row + 1 + width]) for row in range(0, len(rows), width + 3)]
    if places != sorted(places) or places[-1] != table.start():
        raise ValueError
    objects = [pdf[start:end] for start, end in itertools.pairwise(places)]
    descriptions = [description for description in map(DESCRIPTION.match, objects) if description]
    if len(descriptions) != pdf.count(b"/FontFile2 "):
        raise ValueError
    changed = False
    for description in descriptions:
        number = int(description["file"])
        file = FILE.match(objects[number - 1])
        font = zlib.decompress(objects[number - 1][file.end() :])
        corrected = correct_font(font)
        if corrected != font:
            compressed = zlib.compress(corrected)
            objects[number - 1] = file[0] + compressed + STREAM_END
            # La taille d'une police est dans un objet à part, qui ne sert qu'à elle.
            size_number = int(file["size"])
            if pdf.count(b"/Length %d 0 R\n" % size_number) != 1:
                raise ValueError
            objects[size_number - 1] = b"%d 0 obj\n%d\nendobj\n" % (size_number, len(compressed))
            changed = True
    if not changed:
        return pdf
    new_places = list(itertools.accumulate(map(len, objects), initial=places[0]))
    new_rows = [struct.pack(">BIH", 0, 0, 65535), *(struct.pack(">BIH", 1, place, 0) for place in new_places)]
    compressed = zlib.compress(b"".join(new_rows))
    # Chaque place occupe maintenant quatre octets.
    header = table[1] + b"%d" % len(compressed) + table[2] + b"4" + table[4]
    end = b"startxref\n%d\n%%%%EOF\n" % new_places[-1]
    return b"".join([pdf[: places[0]], *objects, header, compressed, STREAM_END, end])


def correct_font(font):
    """Renvoie cette police TrueType, dont la table des caractères n'annonce plus d'entrée si leur nombre était faux."""
    # Un en-tête de 12 octets, qui dit combien de tables il y a, puis 16 octets pour chacune : son nom, sa place…
    (count,) = struct.unpack_from(">H", font, 4)
    tables = {font[row : row + 4]: struct.unpack_from(">II", font, row + 8) for row in range(12, 12 + 16 * count, 16)}
    start, size = tables[b"cmap"]
    # Une seule liste, de format 6, dont les codes commencent à 0. Son en-tête de 22 octets finit par son nombre
    # d'entrées, de deux octets chacune.
    if font[start : start + 20] != struct.pack(">4HI4H", 0, 1, 1, 0, 12, 6, size - 12, 0, 0):
        raise ValueError
    (announced,) = struct.unpack_from(">H", font, start + 20)
    return font if announced == (size - 22) // 2 else font[: start + 20] + bytes(2) + font[start + 22 :]
