"""Compare des pages dessinées à celles attendues, par la couleur moyenne de leurs carrés de 2 mm.

Deux logiciels qui dessinent la même page s'écartent d'une vingtaine au plus, sur 255. Des caractères absents, déplacés
ou d'une autre police dépassent TOLERANCE.

Usage, pour refaire les pages attendues avec pdftoppm, un outil de poppler :
python3 tests/drawn_pages.py FICHIER_PDF FICHIER_PPM
"""

import re
import struct
import subprocess
import sys
from pathlib import Path

# En points par pouce, et en pixels : un carré fait alors 2 mm de côté.
RESOLUTION, SIDE = 100, 8
TOLERANCE = 30


def read_ppm(content):
    """Lit les images d'un fichier PPM : la largeur, la hauteur et les pixels de chacune, sur trois octets."""
    images, place = [], 0
    while place < len(content):
        header = re.compile(rb"P6\n(\d+) (\d+)\n255\n").match(content, place)
        width, height = map(int, header.groups())
        place = header.end() + 3 * width * height
        images.append((width, height, content[header.end() : place]))
    return images


def read_bmp(content):
    """Lit de même une image BMP. Ses lignes vont de bas en haut, et ses couleurs du bleu au rouge."""
    (start,), (width, height, _, bits) = struct.unpack_from("<I", content, 10), struct.unpack_from("<iiHH", content, 18)
    # Une ligne occupe toujours un multiple de quatre octets.
    step, size = bits // 8, (width * bits // 8 + 3) // 4 * 4
    lines = [content[place : place + width * step] for place in range(start, start + size * height, size)]
    pixels = bytearray(3 * width * height)
    for color in range(3):
        pixels[color::3] = b"".join(line[2 - color :: step] for line in reversed(lines))
    return width, height, bytes(pixels)


def reduce(image):
    """Réduit une image à un pixel par carré, de sa couleur moyenne."""
    width, height, pixels = image
    columns, rows = width // SIDE, height // SIDE
    colors = bytearray()
    for row in range(rows):
        lines = [pixels[3 * width * y : 3 * width * (y + 1)] for y in range(SIDE * row, SIDE * (row + 1))]
        for start in range(0, 3 * SIDE * columns, 3 * SIDE):
            for color in range(start, start + 3):
                colors.append(sum(sum(line[color : start + 3 * SIDE : 3]) for line in lines) // SIDE**2)
    return columns, rows, bytes(colors)


def largest_difference(images, expected):
    """Donne le plus grand écart de couleur, sur 255, entre des pages et celles attendues, déjà réduites."""
    pages = [reduce(image) for image in images]
    sizes, expected_sizes = ([(width, height) for width, height, _ in series] for series in (pages, expected))
    if sizes != expected_sizes:
        raise AssertionError(f"des pages de {sizes} carrés, au lieu de {expected_sizes}")
    pairs = ((page, other) for (*_, page), (*_, other) in zip(pages, expected))
    return max(abs(a - b) for page, other in pairs for a, b in zip(page, other))


def main(pdf, expected):
    drawn = subprocess.run(["pdftoppm", "-r", str(RESOLUTION), pdf], capture_output=True, check=True).stdout
    Path(expected).write_bytes(b"".join(b"P6\n%d %d\n255\n%b" % reduce(image) for image in read_ppm(drawn)))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
