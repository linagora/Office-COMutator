"""Petites images d'essai, faites octet par octet : celles que les deux moteurs gardent, et celles qu'ils perdent."""

import base64
import gzip
import struct


def bitmap(header_size=40, compression=0):
    """Un BMP d'un point. Les moteurs le perdent s'il est compressé, ou si son en-tête n'a pas la taille habituelle."""
    header = struct.pack("<IiiHHIIiiII", header_size, 1, 1, 1, 24, compression, 4, 2835, 2835, 0, 0)
    header = header.ljust(header_size, b"\0")
    start = 14 + len(header)
    return struct.pack("<2sIHHI", b"BM", start + 4, 0, 0, start) + header + b"\x1e\x1e\xdc\0"


# Un rectangle, dans les deux formats vectoriels de Windows.
EMF = (
    struct.pack("<II8i4s", 1, 88, 0, 0, 99, 99, 0, 0, 2646, 2646, b" EMF")
    + struct.pack("<IIIHHIII4i", 0x10000, 132, 3, 1, 0, 0, 0, 0, 1920, 1080, 508, 286)
    + struct.pack("<II4i", 43, 24, 10, 10, 90, 90)
    + struct.pack("<5I", 14, 20, 0, 16, 20)
)
WMF = (
    struct.pack("<HHHIHIH", 1, 9, 0x300, 33, 0, 7, 0)
    + struct.pack("<IHh", 4, 0x103, 8)
    + struct.pack("<IHhh", 5, 0x20B, 0, 0)
    + struct.pack("<IHhh", 5, 0x20C, 1440, 1440)
    + struct.pack("<IH4h", 7, 0x41B, 1300, 1300, 100, 100)
    + struct.pack("<IH", 3, 0)
)
PLACEABLE_WMF = struct.pack("<IH4hHIH", 0x9AC6CDD7, 0, 0, 0, 1440, 1440, 1440, 0, 0x52B1) + WMF

KEPT = {
    "PNG": base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
    ),
    "JPEG": base64.b64decode(
        "/9j/4AAQSkZJRgABAQEASABIAAD/2wBDAP//////////////////////////////////////////////////////////////////////////"
        "////////////wgALCAABAAEBAREA/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxA="
    ),
    "GIF": base64.b64decode("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7"),
    "SVG": b'<?xml version="1.0"?><svg xmlns="http://www.w3.org/2000/svg" width="9" height="9">'
    b'<rect width="9" height="9"/></svg>',
    "BMP": bitmap(),
    "EMF": EMF,
    "WMF": WMF,
    "WMF avec sa taille": PLACEABLE_WMF,
}
LOST = {
    "BMP transparent": bitmap(header_size=124),
    "BMP d'OS/2": bitmap(header_size=12),
    "BMP compressé": bitmap(compression=1),
    "EMZ": gzip.compress(EMF),
    "WMZ": gzip.compress(PLACEABLE_WMF),
    "TIFF d'un PC": b"II*\0\x08\0\0\0",
    "TIFF d'un Mac": b"MM\0*\0\0\0\x08",
    "TIFF avec un commentaire en SVG": b"II*\0\x08\0\0\0<svg/>",
    "WebP": b"RIFF\x1a\0\0\0WEBPVP8L",
    "AVIF": b"\0\0\0\x1cftypavif",
    "fichier vide": b"",
}
