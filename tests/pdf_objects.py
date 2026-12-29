"""Lit les objets d'un PDF des moteurs, et fabrique des PDF aux pages blanches, avec la seule bibliothèque standard.

N'emploie pas engine-adapter/pdf_fonts.py, qu'il sert à vérifier.
"""

import re
import struct
import zlib

A4 = 595, 842
# Le numéro d'un objet, sa description, puis ce qui la suit : un contenu, ou rien.
OBJECT = re.compile(rb"(\d+) 0 obj\n(.*?)\n(stream\r\n|endobj\n)", re.DOTALL)


def read_objects(pdf):
    """Donne chaque objet d'un PDF : {numéro: (description, contenu décompressé)}.

    Échoue si un objet n'est pas à la place, ou pas de la taille, que le PDF annonce.
    """
    table_place = int(re.search(rb"\nstartxref\n(\d+)\n%%EOF\n$", pdf)[1])
    _, description, table = read_object(pdf, table_place, {})
    width = int(re.search(rb"/W \[ 1 (\d) 2 \]", description)[1])
    rows = [table[start : start + 3 + width] for start in range(0, len(table), 3 + width)]
    places = {number: int.from_bytes(row[1:-2]) for number, row in enumerate(rows) if row[0]}
    objects = {}
    for number, place in places.items():
        found, *objects[number] = read_object(pdf, place, places)
        if found != number:
            raise AssertionError(f"objet {found} à la place de l'objet {number}")
    return objects


def read_object(pdf, place, places):
    """Lit l'objet qui commence à cette place : son numéro, sa description et son contenu décompressé.

    `places` donne celle des autres, car la taille d'un contenu peut être dans un objet à part.
    """
    start = OBJECT.match(pdf, place)
    number, description = int(start[1]), start[2]
    if start[3] == b"endobj\n":
        return number, description, b""
    size, is_apart = re.search(rb"/Length (\d+)( 0 R)?", description).groups()
    if is_apart:
        _, size, _ = read_object(pdf, places[int(size)], places)
    end = start.end() + int(size)
    if not pdf.startswith(b"\nendstream\nendobj\n", end):
        raise AssertionError(f"l'objet {number} n'a pas la taille qu'il annonce")
    content = pdf[start.end() : end]
    # Les moteurs disent compressé le contenu d'une page vide, qui n'a aucun octet.
    is_compressed = content and b"/FlateDecode" in description
    return number, description, zlib.decompress(content) if is_compressed else content


def is_font(description):
    """Dit si cet objet est le fichier d'une police TrueType."""
    return b"/Length1 " in description


def character_table(font):
    """Donne la place et la taille de la table des caractères (`cmap`) d'une police TrueType."""
    (count,) = struct.unpack_from(">H", font, 4)
    tables = {font[row : row + 4]: struct.unpack_from(">II", font, row + 8) for row in range(12, 12 + 16 * count, 16)}
    return tables[b"cmap"]


def check_fonts(pdf):
    """Échoue si une police annonce encore des caractères : Windows mettrait Arial à la place."""
    for description, font in read_objects(pdf).values():
        if is_font(description):
            place, _ = character_table(font)
            (count,) = struct.unpack_from(">H", font, place + 20)
            if count:
                raise AssertionError(f"une police annonce {count} caractères")


def without_sizes(pdf):
    """Donne les objets d'un PDF, sans ce que change le nombre de caractères d'une police.

    C'est ce nombre lui-même, puis la taille des polices et la place des objets.
    """
    objects = {}
    for number, (description, content) in read_objects(pdf).items():
        if is_font(description):
            place, _ = character_table(content)
            content = content[: place + 20] + content[place + 22 :]
        if not description.isdigit() and b"/Type /XRef" not in description:
            objects[number] = description, content
    return objects


def blank_pages(*sizes, mark=None):
    """Fabrique un PDF aux pages blanches, de ces largeurs et hauteurs, en points.

    Avec `mark`, chacune porte un carré noir d'un pouce, à cette distance de sa gauche et de son haut.
    """
    drawings = [b"%f %f 72 72 re f" % (mark[0], height - mark[1] - 72) if mark else b"" for _, height in sizes]
    first = 3 + len(sizes)
    pages = [
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 %f %f] /Contents %d 0 R >>" % (*size, number)
        for number, size in enumerate(sizes, first)
    ]
    contents = [b"<< /Length %d >>\nstream\n%s\nendstream" % (len(drawing), drawing) for drawing in drawings]
    numbers = b" ".join(b"%d 0 R" % number for number in range(3, first))
    start = b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [%s] /Count %d >>" % (numbers, len(pages))
    pdf, places, objects = b"%PDF-1.4\n", b"", (*start, *pages, *contents)
    for number, content in enumerate(objects, 1):
        places += b"%010d 00000 n \n" % len(pdf)
        pdf += b"%d 0 obj\n%s\nendobj\n" % (number, content)
    size = len(objects) + 1
    table = b"xref\n0 %d\n0000000000 65535 f \n%s" % (size, places)
    return pdf + table + b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (size, len(pdf))
