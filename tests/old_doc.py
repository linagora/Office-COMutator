"""Écrit un `.doc`, l'ancien format de Word (97 à 2003), avec la seule bibliothèque standard.

Il contient juste ce qu'il faut pour que Word et les moteurs l'ouvrent. Son texte emploie les marques de ce format :
« \\r » finit un paragraphe ; « \\x07 », une cellule, puis une ligne de tableau ; « \\x01 » est une image ; un champ
s'écrit « \\x13 code \\x14 résultat \\x15 ». Ici, « \\x06 » finit une cellule ou une ligne d'un tableau dans un autre.
Ce format l'écrit comme une fin de paragraphe.
"""

import itertools
import re
import struct

SECTOR = 512
# Fin d'une chaîne de secteurs, absence de secteur ou d'entrée, puis secteurs de la table des secteurs elle-même, et de
# la suite de ses places.
END, NONE, TABLE, PLACES = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFC
# Numéros de quelques types de champ. Word relit de toute façon leur code.
FIELDS = {"REF": 3, "AUTHOR": 17, "DATE": 31, "PAGE": 33, "HYPERLINK": 88, "SHAPE": 95}


def pad(content, size):
    return content + bytes(-len(content) % size)


def compound_file(streams, storages=()):
    """Écrit un fichier OLE, avec ces flux, {nom: contenu}, et ces dossiers vides."""
    sectors, chains = b"", []

    def add(content):
        """Range un contenu dans des secteurs qui se suivent, et renvoie le premier."""
        nonlocal sectors
        first, content = len(chains), pad(content, SECTOR)
        sectors += content
        chains.extend([*range(first + 1, first + len(content) // SECTOR), END])
        return first

    def entry(name, kind, right=NONE, child=NONE, start=0, size=0):
        name = (name + "\0").encode("utf-16-le")
        return struct.pack("<64sHBBIII36xIQ", name, len(name), kind, 1, NONE, right, child, start, size)

    # Un flux de moins de 4096 octets serait rangé autrement.
    contents = {name: content.ljust(4096, b"\0") for name, content in streams.items()}
    names = sorted([*contents, *storages], key=lambda name: (len(name), name.upper()))
    entries = [entry("Root Entry", 5, child=1, start=END)]
    for number, name in enumerate(names, 1):
        # Chaque entrée est à droite de la précédente.
        right = number + 1 if number < len(names) else NONE
        content = contents.get(name)
        entries.append(entry(name, 2, right, NONE, add(content), len(content)) if content else entry(name, 1, right))
    directory = add(b"".join(entries))
    # La table décrit aussi les secteurs qu'elle occupe. L'en-tête donne la place des 109 premiers. D'autres secteurs
    # donnent la suite, 127 par 127.
    first, count, others = len(chains), 1, 0
    while (first + count + others) * 4 > count * SECTOR:
        count += 1
        others = -((109 - count) // 127)
    last = first + count
    chains.extend([*[TABLE] * count, *[PLACES] * others])
    chains.extend([NONE] * (count * SECTOR // 4 - len(chains)))
    places = [*range(first, last), *[NONE] * (109 + 127 * others - count)]
    head = struct.pack("<8s16x5H6x", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", 0x3E, 3, 0xFFFE, 9, 6)
    head += struct.pack("<9I", 0, count, directory, 0, 4096, END, 0, last if others else END, others)
    head += struct.pack("<109I", *places[:109])
    tables = struct.pack(f"<{len(chains)}I", *chains)
    for number in range(others):
        following = last + number + 1 if number + 1 < others else END
        tables += struct.pack("<128I", *places[109 + 127 * number :][:127], following)
    return head + sectors + tables


def record(first, kind, content):
    """Un élément de dessin."""
    return struct.pack("<HHI", first, kind, len(content)) + content


def picture(png):
    """Une image dans le texte, de 1 cm de côté. Sans PNG, il n'en reste que le cadre."""
    shape = record(0x4B2, 0xF00A, struct.pack("<II", 1025, 0xA00)) + record(0x13, 0xF00B, struct.pack("<HI", 0x4104, 1))
    content = record(0xF, 0xF004, shape)
    if png:
        image = record(0x6E00, 0xF01E, bytes([1] * 16 + [255]) + png)
        content += record(0x62, 0xF007, struct.pack("<BB16sHII8x", 6, 6, bytes([1] * 16), 255, len(image), 1) + image)
    return struct.pack("<IHH20x4H32x", 68 + len(content), 68, 0x64, 567, 567, 1000, 1000) + content


def style(number, kind, parent, name, *properties):
    """Un style de paragraphe (1) ou de caractère (2), avec ses réglages."""
    content = struct.pack("<H", len(name)) + (name + "\0").encode("utf-16-le")
    content += b"".join(struct.pack("<H", len(one)) + pad(one, 2) for one in properties)
    size, following = 10 + len(content), 10 if kind == 2 else 0
    links = kind | parent << 4, len(properties) | following << 4
    return struct.pack("<6H", size, number, *links, size, 0) + content


STYLES = {
    # 11 points, en français.
    0: style(0, 1, 0xFFF, "Normal", b"\0\0", struct.pack("<4H", 0x4A43, 22, 0x486D, 0x40C)),
    10: style(65, 2, 0xFFF, "Default Paragraph Font", b""),
}
STYLE_SHEET = struct.pack("<10H", 18, 15, 10, 1, 91, 15, 0, 0, 0, 0)
STYLE_SHEET += b"".join(STYLES.get(number, b"\0\0") for number in range(15))
FONT = struct.pack("<BH36x", 0x26, 400) + "Arial\0".encode("utf-16-le")
FONTS = struct.pack("<HHB", 1, 0, len(FONT)) + FONT
# Une page A4, avec des marges de 2,5 cm.
SECTION = struct.pack("<6H", 0xB01F, 11906, 0xB020, 16838, 0xB021, 1417)
SECTION += struct.pack("<6H", 0xB022, 1417, 0x9023, 1417, 0x9024, 1417)


def old_doc(
    body,
    header="",
    pictures=(),
    columns=2,
    storages=(),
    tables={},
    flags=0,
    settings=0,
    modifier=0,
    state=0x80,
    copies=1,
):
    """Écrit un `.doc` avec ce corps et cet en-tête de page. Chaque « \\x01 » prend l'image suivante.

    `tables` ajoute des tableaux, {numéro: contenu}, à ceux qui décrivent le texte. `flags` et `settings` ajoutent des
    drapeaux et des réglages, `modifier` met en forme tout le texte à la façon d'un enregistrement rapide, et `state`
    est l'état des champs : 0x8C pour ceux que Word vient de créer, 0x90 pour des champs verrouillés. `copies` donne
    plusieurs fois tout le texte au même endroit du fichier, ce que la dernière position ne montre pas.
    """
    margins = f"{header}\r\r" if header else ""
    text = f"{body}{margins}\r" if header else body
    # Comme Word, qui n'écrit pas non plus ces trois signes sur un octet.
    is_latin = not {*"€Žž"} & {*text} and text.encode("cp1252", "ignore").decode("cp1252") == text
    width, encoding = (1, "cp1252") if is_latin else (2, "utf-16-le")
    # Place du texte dans le flux, après l'en-tête.
    start = 4 * SECTOR
    document, data = bytearray(pad(text.replace("\x06", "\r").encode(encoding), SECTOR)), b""
    section = start + len(document)
    document += pad(struct.pack("<H", len(SECTION)) + SECTION, SECTOR)

    def describe(spans, read_properties):
        """Écrit la mise en forme de chaque passage, dans une page à lui, et renvoie le tableau de ces pages."""
        pages = []
        for first, last in spans:
            page = struct.pack("<IIB91x", start + width * first, start + width * last, 50)
            pages.append((start + len(document)) // SECTOR)
            document.extend((page + read_properties(text[first:last])).ljust(SECTOR - 1, b"\0") + b"\1")
        limits = [start + width * position for position in (*(first for first, _ in spans), len(text))]
        return struct.pack(f"<{len(limits) + len(pages)}I", *limits, *pages)

    pictures, marks = iter(pictures), {mark: itertools.count(1) for mark in "\x06\x07"}

    def character_properties(run):
        nonlocal data
        properties = b""
        if run == "\x01":
            properties = struct.pack("<HI", 0x6A03, len(data))
            data += picture(next(pictures))
        if run in "\x01\x02\x03\x04\x05\x08\x13\x14\x15":
            # Une marque, et non le caractère de ce numéro.
            properties += struct.pack("<HB", 0x0855, 1)
        return bytes([len(properties)]) + properties

    def paragraph_properties(paragraph):
        properties, mark = struct.pack("<H", 0), paragraph[-1]
        if mark in marks:
            is_nested = mark == "\x06"
            properties += struct.pack("<HBHIHB", 0x2416, 1, 0x6649, 1 + is_nested, 0x244B, is_nested)
            if next(marks[mark]) % (columns + 1) == 0:
                width = 8000 // columns // (1 + is_nested)
                edges = struct.pack(f"<B{columns + 1}h", columns, *(width * n for n in range(columns + 1)))
                cells = struct.pack("<HH16s", 0, width, struct.pack("<4B", 4, 1, 0, 0) * 4) * columns
                row = 0x244C if is_nested else 0x2417
                properties += struct.pack("<HBHH", row, 1, 0xD608, len(edges + cells) + 1) + edges + cells
        properties = pad(properties, 2)
        return bytes([0, len(properties) // 2]) + properties

    def fields(part):
        found = list(re.finditer("[\x13-\x15]", part))
        if not found:
            return b""
        marks = b""
        for mark in found:
            kind = FIELDS.get(part[mark.end() :].split()[0], 1) if mark[0] == "\x13" else 0xFF
            marks += struct.pack("<BB", ord(mark[0]), state if mark[0] == "\x15" else kind)
        return struct.pack(f"<{len(found) + 1}I", *(mark.start() for mark in found), len(part)) + marks

    runs = [match.span() for match in re.finditer("[\x01-\x05\x08\x13-\x15]|[^\x01-\x05\x08\x13-\x15]+", text)]
    paragraphs = [match.span() for match in re.finditer("[^\r\x06\x07]*[\r\x06\x07]", text)]
    settings = struct.pack("<2HI4H", 0x20, 4, 0x1888_0830 | settings, 0xF000, 708, 0, 0x168)
    address = start * 2 | 0x40000000 if is_latin else start
    positions = struct.pack(f"<{copies + 1}I", *range(0, len(text) * copies, len(text)), len(text))
    pieces = struct.pack("<HIH", 0, address, modifier) * copies
    tables = {
        1: STYLE_SHEET,
        6: struct.pack("<IIHIHI", 0, len(body), 0, section, 0, 0),
        12: describe(runs, character_properties),
        13: describe(paragraphs, paragraph_properties),
        15: FONTS,
        16: fields(body),
        17: fields(margins),
        31: settings.ljust(500, b"\0"),
        33: struct.pack("<BI", 2, len(positions + pieces)) + positions + pieces,
        **tables,
    }
    if header:
        # Seul l'en-tête des pages impaires, qui est aussi celui de toutes les pages, a un texte.
        tables[11] = struct.pack("<14I", *[0] * 8, *[len(margins) - 1] * 5, len(margins) + 1)

    head = bytearray(start)
    struct.pack_into("<7H", head, 0, 0xA5EC, 0xC1, 0, 0x40C, 0, 0x12F0 | flags, 0xBF)
    struct.pack_into("<II", head, 24, start, start + width * len(text))
    struct.pack_into("<H28xHI", head, 32, 14, 22, start + len(document))
    struct.pack_into("<III", head, 76, len(body), 0, len(margins))
    # Nombre de tableaux de Word 97, ou de Word 2007.
    struct.pack_into("<H", head, 152, 93 if max(tables) < 93 else 183)
    contents = b""
    for number, content in tables.items():
        struct.pack_into("<II", head, 154 + 8 * number, len(contents), len(content))
        contents += pad(content, 4)
    streams = {"WordDocument": bytes(head + document), "1Table": contents} | ({"Data": data} if data else {})
    return compound_file(streams, storages)


def damaged_docs(doc):
    """Donne des variantes abîmées ou piégées d'un `.doc` sans image, {défaut: contenu}."""

    def read(place):
        return struct.unpack_from("<I", doc, place)[0]

    def write(place, number):
        return doc[:place] + struct.pack("<I", number) + doc[place + 4 :]

    def sector(number):
        return SECTOR * (number + 1)

    directory, chains = read(48), sector(read(76))
    # Entrées du dossier : la racine, les tableaux, puis le texte.
    tables, text = (sector(directory) + 128 * number for number in (1, 2))
    header, first_table = sector(read(text + 116)), sector(read(tables + 116))
    pieces = header + 154 + 8 * 33
    text_table = first_table + read(pieces)
    return {
        "fichier tronqué": doc[:-SECTOR],
        "secteurs d'un flux qui tournent en rond": write(chains + 4 * read(text + 116), read(text + 116)),
        "secteurs du dossier qui tournent en rond": write(chains + 4 * directory, directory),
        "entrée du dossier suivie d'elle-même": write(tables + 72, 1),
        "flux plus long que le fichier": write(text + 120, 2**31 - 1),
        "petit flux absent": write(text + 120, 100),
        "table hors de son flux": write(pieces, 2**31),
        "table des morceaux trop longue": write(text_table + 1, 2**32 - 8),
        "texte plus long que le fichier": write(text_table + 9, 2**31),
        "morceau de texte hors du fichier": write(text_table + 15, 2**30 - 2),
    }
