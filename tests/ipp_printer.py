"""Une fausse imprimante du réseau, pour lire les réglages que Windows joint à un travail.

Elle parle IPP (RFC 8010 et 8011), et Windows a un pilote pour toutes celles qui le parlent. Rien ne sort : elle garde
les réglages et le document de chaque travail. Elle ne répond qu'aux demandes et n'annonce que les attributs que Windows
emploie.
"""

import struct
import threading
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

# Le début d'un groupe d'attributs, puis le genre d'une valeur.
OPERATION, JOB, END, PRINTER = 1, 2, 3, 4
INTEGER, BOOLEAN, ENUM, RESOLUTION, RANGE = 0x21, 0x22, 0x23, 0x32, 0x33
COLLECTION, END_COLLECTION, MEMBER = 0x34, 0x37, 0x4A
TEXT, NAME, KEYWORD, URI, CHARSET, LANGUAGE, MIME = 0x41, 0x42, 0x44, 0x45, 0x47, 0x48, 0x49
# Comment s'écrit une valeur qui n'est pas un texte.
NUMBERS = {INTEGER: ">i", ENUM: ">i", BOOLEAN: ">?", RESOLUTION: ">iib", RANGE: ">ii"}

VALIDATE_JOB, CREATE_JOB, SEND_DOCUMENT, GET_JOB, GET_PRINTER = 4, 5, 6, 9, 11
OK, NOT_SUPPORTED = 0, 0x0501
PROCESSING, COMPLETED = 5, 9

# La largeur et la hauteur de chaque papier, en centièmes de millimètre.
PAPERS = {"iso_a4_210x297mm": (21000, 29700), "iso_a5_148x210mm": (14800, 21000)}
TRAYS = "tray-1", "tray-2"
MARGINS = [f"media-{side}-margin" for side in ("top", "bottom", "left", "right")]
RESOLUTIONS = "printer-resolution-default", "printer-resolution-supported", "pwg-raster-document-resolution-supported"
DOTS_PER_INCH = 3


def describe_paper(name, tray):
    width, height = PAPERS[name]
    size = {"x-dimension": (INTEGER, width), "y-dimension": (INTEGER, height)}
    margins = {margin: (INTEGER, 300) for margin in MARGINS}
    return {"media-size": (COLLECTION, size), "media-source": (KEYWORD, tray), **margins}


def describe_printer(address, identity):
    """Ce que cette imprimante sait faire : recto verso, couleur, deux papiers et deux bacs."""
    a4 = "iso_a4_210x297mm"
    formats = "application/pdf", "image/pwg-raster", "application/octet-stream"
    return (
        (KEYWORD, "ipp-versions-supported", "1.1", "2.0"),
        # Celles que la norme exige, même si Windows ne les emploie pas toutes.
        (ENUM, "operations-supported", 2, VALIDATE_JOB, CREATE_JOB, SEND_DOCUMENT, 8, GET_JOB, 10, GET_PRINTER),
        (URI, "printer-uri-supported", address),
        (KEYWORD, "uri-authentication-supported", "none"),
        (KEYWORD, "uri-security-supported", "none"),
        (URI, "printer-uuid", identity),
        (NAME, "printer-name", "Essai"),
        (TEXT, "printer-info", "Essai"),
        (TEXT, "printer-make-and-model", "Office-COMutator Essai"),
        (TEXT, "printer-device-id", "MFG:Office-COMutator;MDL:Essai;CMD:PDF,PWGRaster;"),
        (BOOLEAN, "printer-is-accepting-jobs", True),
        # Libre. Sans son état, Windows ne lui envoie rien.
        (ENUM, "printer-state", 3),
        (KEYWORD, "printer-state-reasons", "none"),
        (MIME, "document-format-default", formats[-1]),
        (MIME, "document-format-supported", *formats),
        (KEYWORD, "compression-supported", "none"),
        (RANGE, "copies-supported", (1, 99)),
        (KEYWORD, "sides-default", "one-sided"),
        (KEYWORD, "sides-supported", "one-sided", "two-sided-long-edge", "two-sided-short-edge"),
        (KEYWORD, "print-color-mode-default", "color"),
        (KEYWORD, "print-color-mode-supported", "color", "monochrome"),
        (KEYWORD, "media-default", a4),
        (KEYWORD, "media-supported", *PAPERS),
        (COLLECTION, "media-size-supported", *(describe_paper(name, TRAYS[0])["media-size"][1] for name in PAPERS)),
        (KEYWORD, "media-source-supported", "auto", *TRAYS),
        (KEYWORD, "media-col-supported", "media-size", "media-source", *MARGINS),
        (COLLECTION, "media-col-default", describe_paper(a4, TRAYS[0])),
        (COLLECTION, "media-col-ready", *(describe_paper(a4, tray) for tray in TRAYS)),
        (COLLECTION, "media-col-database", *(describe_paper(name, tray) for name in PAPERS for tray in TRAYS)),
        *((INTEGER, f"{margin}-supported", 300) for margin in MARGINS),
        *((RESOLUTION, name, (300, 300, DOTS_PER_INCH)) for name in RESOLUTIONS),
        (KEYWORD, "pwg-raster-document-sheet-back", "normal"),
        (KEYWORD, "pwg-raster-document-type-supported", "srgb_8", "sgray_8"),
    )


def encode(tag, name, *values):
    """Écrit un attribut et ses valeurs. Seule la première porte son nom."""
    written = b""
    for value in values:
        if tag == COLLECTION:
            written += encode_value(tag, name, b"")
            for member, (kind, *member_values) in value.items():
                written += encode_value(MEMBER, "", member.encode()) + encode(kind, "", *member_values)
            written += encode_value(END_COLLECTION, "", b"")
        elif tag in NUMBERS:
            numbers = value if isinstance(value, tuple) else (value,)
            written += encode_value(tag, name, struct.pack(NUMBERS[tag], *numbers))
        else:
            written += encode_value(tag, name, value.encode())
        name = ""
    return written


def encode_value(tag, name, content):
    return struct.pack(f">BH{len(name)}sH", tag, len(name), name.encode(), len(content)) + content


class Request:
    """Une demande de Windows : son opération, ses attributs, et le document qui les suit."""

    def __init__(self, body):
        self.version, self.operation, self.number = struct.unpack_from(">2sHi", body)
        self.body, self.place, self.attributes = body, 8, {}
        name = None
        while body[self.place] != END:
            # Un groupe commence.
            if body[self.place] < 0x10:
                self.place += 1
                continue
            tag, given, content = self.read_value()
            name = given or name
            self.attributes.setdefault(name, []).append(self.decode(tag, content))
        self.document = body[self.place + 1 :]

    def read_value(self):
        tag, size = struct.unpack_from(">BH", self.body, self.place)
        start = self.place + 3 + size
        name = self.body[start - size : start].decode()
        (size,) = struct.unpack_from(">H", self.body, start)
        self.place = start + 2 + size
        return tag, name, self.body[start + 2 : self.place]

    def decode(self, tag, content):
        if tag == COLLECTION:
            members = {}
            while (part := self.read_value())[0] != END_COLLECTION:
                kind, _, content = part
                if kind == MEMBER:
                    member = content.decode()
                else:
                    members[member] = self.decode(kind, content)
            return members
        return struct.unpack(">i", content)[0] if tag in (INTEGER, ENUM) else content.decode("utf-8", "replace")


class IppPrinter(ThreadingHTTPServer):
    """L'imprimante, à une adresse de ce poste. `jobs` garde les réglages et le document de chaque travail reçu."""

    daemon_threads = True

    def __init__(self):
        super().__init__(("127.0.0.1", 0), Handler)
        self.address = f"http://127.0.0.1:{self.server_port}/ipp/print"
        # Windows n'envoie rien à une imprimante qui change d'identité.
        self.identity = uuid.uuid4().urn
        self.jobs = []
        threading.Thread(target=self.serve_forever, daemon=True).start()

    def __exit__(self, *error):
        self.shutdown()
        super().__exit__(*error)

    def answer(self, request):
        """Donne le statut, puis le genre et les attributs du groupe qui répond, s'il y en a un."""
        operation, (number,) = request.operation, request.attributes.get("job-id", [0])
        if operation == GET_PRINTER:
            return OK, PRINTER, describe_printer(self.address.replace("http:", "ipp:"), self.identity)
        if operation == VALIDATE_JOB:
            return OK, None, ()
        if operation == CREATE_JOB:
            self.jobs.append({"settings": request.attributes, "document": None})
            number = len(self.jobs)
        elif operation == SEND_DOCUMENT:
            self.jobs[number - 1]["document"] = request.document
        elif operation != GET_JOB:
            return NOT_SUPPORTED, None, ()
        return OK, JOB, self.describe_job(number)

    def describe_job(self, number):
        is_done = self.jobs[number - 1]["document"] is not None
        return (
            (INTEGER, "job-id", number),
            (URI, "job-uri", f"{self.address.replace('http:', 'ipp:')}/{number}"),
            (ENUM, "job-state", COMPLETED if is_done else PROCESSING),
            (KEYWORD, "job-state-reasons", "job-completed-successfully" if is_done else "none"),
        )


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def do_POST(self):
        request = Request(b"".join(self.read_body()))
        status, group, attributes = self.server.answer(request)
        content = struct.pack(">2sHiB", request.version, status, request.number, OPERATION)
        content += encode(CHARSET, "attributes-charset", "utf-8")
        content += encode(LANGUAGE, "attributes-natural-language", "en")
        if group:
            content += bytes([group]) + b"".join(encode(*attribute) for attribute in attributes)
        content += bytes([END])
        self.send_response(200)
        self.send_header("Content-Type", "application/ipp")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def read_body(self):
        """Lit ce qui suit les en-têtes. Windows envoie un document par morceaux, et annonce la taille du reste."""
        if "Content-Length" in self.headers:
            yield self.rfile.read(int(self.headers["Content-Length"]))
            return
        while size := int(self.rfile.readline(), 16):
            yield self.rfile.read(size)
            self.rfile.readline()
        self.rfile.readline()

    def log_message(self, *_):
        pass
