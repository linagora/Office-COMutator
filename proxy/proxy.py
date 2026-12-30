"""Proxy : le service que l'adaptateur COM appelle à la place de Word.

Il tient les sessions, applique les règles de Word et donne au moteur des ordres littéraux.
"""

import contextlib
import datetime
import hmac
import http.client
import io
import ipaddress
import itertools
import json
import logging
import os
import pathlib
import re
import secrets
import shutil
import socket
import ssl
import sys
import threading
import time
import traceback
import typing
import urllib.parse
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer


def read_setting(name, pattern, rule):
    """Lit un réglage, ou arrête le démarrage en disant quelle règle il enfreint."""
    value = os.environ.get(name, "")
    if not re.fullmatch(pattern, value):
        sys.exit(f"{name} doit {rule} : voir README.md.")
    return value


def read_number(name):
    return int(read_setting(name, "[1-9][0-9]{0,5}", "être un nombre entier de 1 à 999999"))


TOKEN = read_setting("COMUTATOR_TOKEN", "[!-~]{32,}", "compter au moins 32 caractères, sans espace ni accent")
MAX_CONTENT_SIZE = read_number("COMUTATOR_MAX_SIZE_MB") * 2**20
MAX_OPERATION_SECONDS = read_number("COMUTATOR_MAX_OPERATION_SECONDS")
MAX_SILENCE_SECONDS = read_number("COMUTATOR_MAX_SILENCE_SECONDS")
ENGINE_SOCKET = "/run/comutator/engine.sock"
CONTENT_TYPES = {
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "pdf": "application/pdf",
}

# Seules demandes acceptées : celles qui ont été comparées à Word, avec les valeurs de chaque argument ou leur motif,
# et None s'il peut être omis. Toute autre pourrait donner un document faux sans le dire.
CREATE = {"application": ["word"]}
# `Documents.Open` par défaut. L'extension du modèle n'est donnée que si elle annonce son contenu.
OPEN = {"method": [None, "Open", "Add"], "extension": [None, "docx", "dotx", "docm", "dotm"]}
# Ni code « ^ », ni caractère de contrôle, ni caractère interdit en XML.
TEXT = r"[^\^\x00-\x1f\ud800-\udfff\ufffe\uffff]"
# Codes « ^ », tabulation, \n, \v (saut de ligne de Word) et \r n'ont été comparés que dans une valeur.
VALUE = re.compile(rf"(?:{TEXT}|[\^\t\n\v\r])*")
# `Selection.HomeKey` : 6 est le document entier, et 0 déplace la sélection sans l'étendre.
HOME = {"Unit": [6], "Extend": [None, 0]}
# `Selection.Find.Execute`, sans remplacement.
FIND = {
    # Lettres latines et ponctuation : pour elles seules, on sait ce que Word trouve d'autre. Exclus : « ^ », les
    # guillemets droits, dont la recherche varie selon leur voisinage, et U+2011, que le moteur prend pour « - ».
    "FindText": [re.compile("[ !#-\\]_-~\u00a0-\u017f\u2010\u2012-\u2027\u2030-\u205e€]{1,255}")],
    "MatchCase": [None, True, False],
    "MatchWholeWord": [None, False],
    "MatchWildcards": [None, False],
    "MatchSoundsLike": [None, False],
    "MatchAllWordForms": [None, False],
    "Forward": [None, True],
    # 1 poursuit la recherche au-delà de la plage. Rien ne reste au-delà de tout le corps, ni avant une sélection placée
    # au début. Ailleurs, l'adaptateur moteur refuse.
    "Wrap": [None, 0, 1],
    "Format": [None, False],
}
REPLACE = FIND | {
    # L'objet de Word dont vient `Find`. Omis, c'est `Content`.
    "object": [None, "Content", "Selection"],
    "ReplaceWith": [None, VALUE],
    # Omis, Word ne remplace que la première occurrence.
    "Replace": [2],
}
# `Selection.TypeText`.
TYPE = {"Text": [VALUE]}
# 16 est le format par défaut de Word, qui écrit alors le même DOCX que pour 12.
DOCX_FORMATS = [12, 16]
SAVE_AS = {
    "method": ["SaveAs2"],
    "FileFormat": [*DOCX_FORMATS, 17],
    # Omis (None) ou donnés ainsi, ces arguments ne changent pas le document de Word.
    "LockComments": [None, False],
    "Password": [None, ""],
    "AddToRecentFiles": [None, True, False, -1],
    "WritePassword": [None, ""],
    "ReadOnlyRecommended": [None, False],
    "EmbedTrueTypeFonts": [None, False],
    "SaveNativePictureFormat": [None, False],
    "SaveFormsData": [None, False],
    "SaveAsAOCELetter": [None, False],
    "Encoding": [None, 0],
    "InsertLineBreaks": [None, False],
    "AllowSubstitutions": [None, False],
    "LineEnding": [None, 0],
    "AddBiDiMarks": [None, False],
    # 0 garde le mode du modèle. Les autres ne changent rien si c'est déjà le sien : voir `check_compatibility_mode`.
    "CompatibilityMode": [None, 0, 11, 12, 14, 15, 65535],
}
EXPORT = {
    "method": ["ExportAsFixedFormat"],
    "ExportFormat": [17],
    # De même. Quand l'application cliente les omet, pywin32 transmet leur valeur par défaut.
    "OpenAfterExport": [None, False],
    "OptimizeFor": [None, 0],
    "Range": [None, 0],
    "From": [None, 1],
    "To": [None, 1],
    "Item": [None, 0],
    # Avec True, le PDF a les propriétés du document, comme avec SaveAs2.
    "IncludeDocProps": [None, False, True],
    "KeepIRM": [None, True],
    "CreateBookmarks": [None, 0],
    "DocStructureTags": [None, True],
    "BitmapMissingFonts": [None, True],
    "UseISO19005_1": [None, False],
}
# Un numéro de page, une suite de pages, puis un choix, comme « 2,4-6;9- ». Un texte sans chiffre n'en désigne aucune.
PAGE = "[1-9][0-9]{0,4}"
PAGE_RUN = f"({PAGE}(-({PAGE})?)?|-{PAGE})"
PAGE_CHOICE = re.compile(f"(?=.{{1,255}}$){PAGE_RUN}([,;] ?{PAGE_RUN})*")
NO_PAGE = re.compile("[^0-9]*")
# `Document.PrintOut`. `read_copies` lit aussi `Copies`, et `choose_pages` les arguments qui choisissent des pages.
PRINT = {
    # L'adaptateur COM attend toujours que Windows ait reçu toutes les pages.
    "Background": [None, True, False],
    "Append": [None, False],
    # 0 prend tout le document, 3 les pages de `From` à `To`, et 4 celles que nomme `Pages`.
    "Range": [None, 0, 3, 4],
    "OutputFileName": [None, ""],
    "From": [None, "", re.compile(f"0|{PAGE}")],
    "To": [None, "", re.compile(PAGE)],
    # 7 ajoute les marques de révision et les commentaires. Aucun document imprimable n'en a.
    "Item": [None, 0, 7],
    "Pages": [None, NO_PAGE, PAGE_CHOICE],
    # 1 ne garde que les pages impaires, et 2 les paires.
    "PageType": [None, 0, 1, 2],
    "PrintToFile": [None, False],
    "Collate": [None, True, False],
    "ActivePrinterMacGX": [None, ""],
    "ManualDuplexPrint": [None, False],
    "PrintZoomColumn": [None, 0],
    "PrintZoomRow": [None, 0],
    "PrintZoomPaperWidth": [None, 0],
    "PrintZoomPaperHeight": [None, 0],
}
# Rien n'est enregistré : les deux derniers arguments sont sans effet.
CLOSE = {"SaveChanges": [0], "OriginalFormat": [None, 0, 1, 2], "RouteDocument": [None, False, True]}
DOCUMENT_OPERATIONS = ("replace", "home", "find", "type", "save", "print", "close")

# Code « ^ » d'une valeur, avec le caractère qui le précise. Seul en fin de valeur, il n'en a pas.
CODE = re.compile(r"\^.?")
# Autres caractères que Word trouve quand il cherche celui de gauche. L'inverse n'est pas vrai.
LOOKALIKES = {" ": "\u00a0\u2005", "'": "‘’", "Ş": "Ș", "ş": "ș", "Ţ": "Ț", "ţ": "ț"}
# Quand la casse est ignorée, Word adapte celle de la valeur au mot trouvé, sauf si le texte cherché commence par
# un symbole. Il ne passe pas non plus d'une casse à l'autre comme Python pour µ, İ et ſ.
CASELESS = re.compile(r"[]{}[()<>«»“”‘’#$%@_*&'+=/\\|~.,;:!?§°€-][^µİſ]*")

# Identifiant stable, statut HTTP, code transmis à l'application cliente, message.
ERRORS = {
    "invalid-request": (400, "0x80070057", "Demande mal formée : {}."),
    "unauthorized": (401, "0x80070005", "Jeton absent ou faux."),
    "unknown-session": (404, "0x800706BA", "La session n'existe pas, ou elle a été quittée."),
    "unknown-document": (404, "0x80010108", "Le document n'existe pas dans cette session, ou il a été fermé."),
    "unexpected-number": (409, "0x80004005", "En-tête Operation-Number absent ou inattendu : le prochain est {}."),
    "incompatible-version": (409, "0x80004005", "Versions incompatibles : {}."),
    "document-too-large": (413, "0x8007000E", "Le document est trop gros : voir {}."),
    "corrupted-template": (422, "0x800A1401", "Le modèle est corrompu, ou n'est ni un DOCX, ni un DOTX, ni un .doc."),
    "wrong-extension": (422, "0x800A141F", "L'extension du modèle annonce un autre contenu que le sien."),
    "old-format": (422, "0x800A1898", "Le modèle est dans l'ancien format de Word, que son extension n'annonce pas."),
    "value-too-long": (422, "0x800A16DE", "La valeur dépasse 255 caractères."),
    "unknown-save-format": (422, "0x800A1200", "SaveAs2 ne connaît pas ce format."),
    "unknown-export-format": (422, "0x80070057", "ExportAsFixedFormat ne connaît pas ce format."),
    "not-a-number": (422, "0x800A141A", "{} n'est pas un nombre."),
    "wrong-number-of-copies": (422, "0x800A141C", "Copies doit être un nombre de 1 à 32767."),
    "no-page": (422, "0x800A1415", "La demande ne désigne aucune page du document."),
    "internal-error": (500, "0x80004005", "Erreur imprévue : voir le journal du proxy."),
    "not-compared": (501, "0x80004001", "Demande refusée, faute de garantie d'un résultat identique à Word : {}."),
    "engine-failure": (502, "0x80004005", "Le moteur a échoué ou ne répond pas."),
    "too-many-documents": (503, "0x8007000E", "Trop de documents sont ouverts : voir COMUTATOR_MAX_DOCUMENTS."),
    "operation-timeout": (504, "0x80004005", "L'opération a trop duré : voir COMUTATOR_MAX_OPERATION_SECONDS."),
}

sessions = {}
sessions_lock = threading.Lock()
# Le journal désigne une session par son numéro, car son identifiant donne accès aux documents.
session_counter = itertools.count(1)


def read_version():
    """Le numéro de version du service, lu dans le fichier VERSION du dépôt, seule source du numéro."""
    here = pathlib.Path(__file__).resolve().parent
    # Dans l'image, VERSION est à côté de proxy.py ; dans le dépôt, à la racine, au-dessus de proxy/.
    for candidate in (here / "VERSION", here.parent / "VERSION"):
        if candidate.is_file():
            return candidate.read_text(encoding="utf-8").strip()
    raise FileNotFoundError("fichier VERSION introuvable")


VERSION = read_version()

# La compatibilité se juge sur le couple majeur.mineur ; le correctif ne compte pas.
VERSION_PATTERN = re.compile(r"(\d+)\.(\d+)\.\d+")


def version_pair(version):
    """Le couple (majeur, mineur) d'un numéro de version, ou None s'il est mal formé."""
    found = VERSION_PATTERN.fullmatch(version) if isinstance(version, str) else None
    return (int(found[1]), int(found[2])) if found else None


def accepts_adapter(adapter):
    """Dit si le service accepte un adaptateur COM de ce couple (majeur, mineur) : le sien, ou le mineur précédent."""
    major, minor = version_pair(VERSION)
    return adapter[0] == major and 0 <= minor - adapter[1] <= 1


# Le dossier, monté en lecture seule, où le site peut placer le certificat du service et sa clé.
TLS_DIR = pathlib.Path("/etc/comutator/tls")
PLAINTEXT_SETTINGS = ("1", "yes", "oui", "true", "vrai")


def tls_context():
    """Le contexte TLS si un certificat et sa clé sont présents, sinon None. Arrête le démarrage si l'un est illisible."""
    certificate, key = TLS_DIR / "cert.pem", TLS_DIR / "key.pem"
    if not (certificate.is_file() and key.is_file()):
        return None
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    try:
        context.load_cert_chain(certificate, key)
    except (ssl.SSLError, OSError) as error:
        sys.exit(f"Certificat ou clé illisibles dans {TLS_DIR} : {error}.")
    return context


def may_serve_plaintext():
    """Sans certificat, le service ne démarre en clair que s'il ne répond qu'à sa machine, ou si un réglage l'autorise."""
    if os.environ.get("COMUTATOR_ALLOW_PLAINTEXT", "").strip().lower() in PLAINTEXT_SETTINGS:
        return True
    address = os.environ.get("COMUTATOR_ADDRESS", "").strip()
    try:
        return ipaddress.ip_address(address).is_loopback
    except ValueError:
        return address == "localhost"


def log(**entry):
    """Écrit une ligne du journal. De l'appelant, n'y figurent que la taille d'un modèle et des noms de polices."""
    now = datetime.datetime.now(datetime.UTC).isoformat(timespec="milliseconds")
    logging.info(json.dumps({"time": now, **{name: value for name, value in entry.items() if value is not None}}))


def log_unexpected_error():
    """Note le type et l'endroit d'une erreur imprévue, sans son message, qui peut citer une demande."""
    error = sys.exception()
    frames = traceback.extract_tb(error.__traceback__)
    log(error=type(error).__name__, at=[f"{frame.filename}:{frame.lineno}" for frame in frames])


class Refusal(Exception):
    """Une demande refusée, avec l'une des erreurs ci-dessus, et les polices qui manquent si elles en sont la cause."""

    def __init__(self, name, detail="", missing_fonts=None):
        self.name = name
        self.missing_fonts = missing_fonts
        self.status, code, message = ERRORS[name]
        self.answer = {"error": {"id": name, "code": code, "message": message.format(detail)}}

    def without_trace(self):
        """Renvoie la même erreur, sans la trace qui garderait en mémoire le contenu de la demande."""
        return Refusal(*self.args)


class EngineConnection(http.client.HTTPConnection):
    def connect(self):
        self.sock = socket.socket(socket.AF_UNIX)
        self.sock.settimeout(self.timeout)
        self.sock.connect(ENGINE_SOCKET)


def call_engine(method, path, deadline, content=b""):
    """Transmet un ordre à l'adaptateur moteur et renvoie sa réponse, attendue jusqu'à `deadline`.

    Plus tard, l'ordre part quand même, mais n'attend plus de réponse : l'adaptateur moteur l'exécutera s'il le peut.
    """
    timeout = max(0.01, deadline - time.monotonic())
    with contextlib.closing(EngineConnection("engine", timeout=timeout)) as connection:
        try:
            connection.request(method, path, content)
            response = connection.getresponse()
            answer = response.read()
        except TimeoutError:
            raise Refusal("operation-timeout") from None
        except (OSError, http.client.HTTPException):
            raise Refusal("engine-failure") from None
    match response.status:
        case 200:
            return answer
        case 404:
            raise Refusal("unknown-document")
        case 409:
            raise Refusal("old-format")
        case 413:
            raise Refusal("document-too-large", "COMUTATOR_MAX_UNPACKED_SIZE_MB")
        case 415:
            raise Refusal("wrong-extension")
        case 422:
            raise Refusal("corrupted-template")
        case 501:
            raise Refusal("not-compared", *json.loads(answer))
        case 503:
            raise Refusal("too-many-documents")
        case _:
            raise Refusal("engine-failure")


def read_arguments(content):
    """Lit les arguments d'une demande. Un argument à `null` est omis."""
    try:
        arguments = json.loads(content)
    # RecursionError : trop de niveaux imbriqués.
    except (ValueError, RecursionError):
        arguments = None
    if not isinstance(arguments, dict):
        raise Refusal("invalid-request", "objet JSON attendu")
    return {name: value for name, value in arguments.items() if value is not None}


def matches(value, expected):
    """Dit si une valeur est celle qui a été comparée à Word, ou si elle en suit le motif."""
    if isinstance(expected, re.Pattern):
        return isinstance(value, str) and expected.fullmatch(value)
    # Python tient True pour égal à 1. Word non : il refuse Wrap=True.
    return value == expected and (value is not True or expected is True)


def check(arguments, compared):
    """Renvoie les arguments d'une demande, ou refuse en le nommant celui qui n'a pas été comparé à Word."""
    for name in {**compared, **arguments}:
        if not any(matches(arguments.get(name), expected) for expected in compared.get(name, [])):
            raise Refusal("not-compared", name)
    return arguments


def translate_search(arguments):
    """Renvoie, pour chaque position du texte cherché, les caractères que Word y trouve.

    Omis, `MatchCase` vaut False.
    """
    text, match_case = arguments["FindText"], arguments.get("MatchCase")
    if not match_case and not CASELESS.fullmatch(text):
        raise Refusal("not-compared", "MatchCase")
    return [found_by(character, match_case) for character in text]


def is_longer(value, limit):
    """Mesure une valeur comme Word, en UTF-16 et avant de l'interpréter : un emoji compte pour deux caractères."""
    return len(value.encode("utf-16-le")) > 2 * limit


def translate(arguments):
    """Traduit les arguments d'un remplacement en ordre littéral pour le moteur, selon les règles de Word.

    Omis, `ReplaceWith` est une valeur vide.
    """
    text, value, match_case = arguments["FindText"], arguments.get("ReplaceWith") or "", arguments.get("MatchCase")
    find = translate_search(arguments)
    if is_longer(value, 255):
        raise Refusal("value-too-long")
    codes = {"^p": "\r", "^^": "^"}
    # « ^& » reprend le texte trouvé, pas le texte cherché : « - » trouve aussi le trait d'union insécable de Word.
    if match_case and max(map(len, find)) == 1 and "-" not in text:
        codes["^&"] = text
    used = CODE.findall(value)
    if not set(used) <= set(codes):
        raise Refusal("not-compared", "ReplaceWith")
    return {
        "find": find,
        "paragraphs": CODE.sub(lambda code: codes[code[0]], value).split("\r"),
        "reuses_text": "^&" in used,
        "from_selection": arguments.get("object") == "Selection",
    }


def found_by(character, match_case):
    """Renvoie les caractères que Word trouve quand il cherche celui-ci."""
    found = character + LOOKALIKES.get(character, "")
    if match_case:
        return found
    forms = [form for one in found for form in (one, one.lower(), one.upper())]
    return "".join(dict.fromkeys(form for form in forms if len(form) == 1))


def read_format(arguments):
    """Renvoie le format que demande un enregistrement, « docx » ou « pdf »."""
    match arguments:
        # Word répond autrement à 28, à 101 et aux nombres qui ne tiennent pas sur 16 bits.
        case {"method": "SaveAs2", "FileFormat": int(number)} if 26 < number < 32768 and number not in (28, 101):
            raise Refusal("unknown-save-format")
        case {"method": "ExportAsFixedFormat", "ExportFormat": int(number)} if number not in (17, 18):
            raise Refusal("unknown-export-format")
    check(arguments, EXPORT if arguments.get("method") == "ExportAsFixedFormat" else SAVE_AS)
    if arguments.get("FileFormat") in DOCX_FORMATS:
        return "docx"
    if arguments.get("CompatibilityMode"):
        # Comparé à Word pour un DOCX seulement.
        raise Refusal("not-compared", "CompatibilityMode")
    return "pdf"


def read_copies(copies):
    """Renvoie le nombre d'exemplaires que demande `Copies`. Word le lit aussi dans un texte, et True en vaut un."""
    if isinstance(copies, str):
        if copies.isalpha():
            raise Refusal("not-a-number", "Copies")
        if re.fullmatch("[0-9]+", copies):
            # Avec plus de cinq chiffres, il y en a trop. Python refuse d'en lire plus de 4 300.
            copies = int(copies.lstrip("0")[:6] or "0")
    if not isinstance(copies, int):
        # D'un texte vide, Word imprime des exemplaires sans fin.
        raise Refusal("not-compared", "Copies")
    if not 1 <= copies <= 32767:
        raise Refusal("wrong-number-of-copies")
    return int(copies)


def choose_pages(arguments, count):
    """Renvoie les pages que demande une impression, dans l'ordre, en suites [début, fin, pas].

    Le document a `count` pages, numérotées à partir de 1. Celles qu'il n'a pas sont ignorées, comme dans Word.
    """
    match arguments.get("Range"):
        case 3:
            choice = f"{arguments.get('From', '')}-{arguments.get('To', '')}"
        case 4:
            choice = arguments.get("Pages", "")
        case _:
            choice = "1-"
    runs = [] if NO_PAGE.fullmatch(choice) else [read_run(run, count) for run in re.split("[,;] ?", choice)]
    if page_type := int(arguments.get("PageType") or 0):
        # Une page sur deux, à partir de la première impaire, ou de la première paire.
        runs = [run[(run.start + page_type) % 2 :: 2] for run in runs]
    if not any(runs):
        # Quand toutes sont après la fin, Word n'imprime rien et ne le dit pas.
        raise Refusal("no-page")
    return [[run[0], run[-1], run.step] for run in runs if run]


def read_run(run, count):
    """Renvoie les pages d'un document que désigne « 3 », « 3-5 », « 5-3 », « 3- » ou « -3 »."""
    first, dash, last = run.partition("-")
    start = int(first or 1)
    end = int(last) if last else count if dash else start
    if last and end < start:
        if start > count:
            raise Refusal("not-compared", "suite à l'envers qui commence après la dernière page")
        return range(start, end - 1, -1)
    return range(max(start, 1), min(end, count) + 1)


class SavedFile(typing.NamedTuple):
    """Un document enregistré, en « docx » ou en « pdf », avec les polices qui manquent au PDF.

    S'il est à imprimer, `print_settings` dit ce que l'imprimante doit faire de ses pages.
    """

    content: bytes
    extension: str
    missing_fonts: list | None
    print_settings: dict | None = None


class Session:
    """Une instance de Word, telle que la voit l'application cliente."""

    def __init__(self):
        self.number = next(session_counter)
        self.lock = threading.Lock()
        self.document_numbers = {}
        self.document_counter = itertools.count(1)
        self.requests_in_progress = 0
        self.last_seen = time.monotonic()
        self.quitted = False
        self.deadline = None
        self.last_number = 0
        self.last_request_hash = None
        self.last_outcome = None
        # Dernière valeur donnée à `Collate`, que Word garde pour les impressions qui l'omettent.
        self.collate = True

    def has_received(self, number, request_hash):
        """Dit si l'appelant renvoie sa dernière demande."""
        return (number, request_hash) == (str(self.last_number), self.last_request_hash)

    def apply_once(self, number, request_hash, operation):
        """Exécute une opération, sauf si l'appelant renvoie sa dernière demande : il reçoit alors le même résultat.

        Seul un document enregistré n'est pas gardé, car il peut être gros : il est enregistré de nouveau.
        """
        if not self.has_received(number, request_hash):
            if self.quitted:
                raise Refusal("unknown-session")
            if number != str(self.last_number + 1):
                raise Refusal("unexpected-number", self.last_number + 1)
            self.last_number += 1
            self.last_request_hash, self.last_outcome = request_hash, None
        if self.last_outcome is None:
            # Reste si une erreur imprévue interrompt l'opération, qui a pu être appliquée quand même.
            self.last_outcome = Refusal("internal-error")
            try:
                self.last_outcome = self.perform(operation)
            except Refusal as refusal:
                self.last_outcome = refusal.without_trace()
        outcome = self.last_outcome
        if isinstance(outcome, SavedFile):
            self.last_outcome = None
        if isinstance(outcome, Refusal):
            raise outcome.without_trace()
        return outcome

    def perform(self, operation):
        """Exécute une opération, dont tous les ordres au moteur partagent la même échéance."""
        self.deadline = time.monotonic() + MAX_OPERATION_SECONDS
        return operation()

    def order(self, document, action, content=b""):
        """Transmet un ordre au moteur et renvoie sa réponse. Après une panne, le document est considéré comme fermé."""
        try:
            return call_engine("POST", f"/{document}/{action}", self.deadline, content)
        except Refusal as refusal:
            if refusal.name in ("engine-failure", "operation-timeout"):
                self.document_numbers.pop(document, None)
                with contextlib.suppress(Refusal):
                    # Une seconde de plus, pour que le moteur soit d'ordinaire arrêté avant que l'appelant l'apprenne.
                    call_engine("POST", f"/{document}/close", self.deadline + 1)
            raise

    def open(self, template, arguments):
        """Ouvre un document. Renvoie son identifiant, et dit si l'original est dans l'ancien format de Word."""
        document = secrets.token_hex(16)
        is_old_format = json.loads(self.order(document, f"open?{urllib.parse.urlencode(arguments)}", template))
        self.document_numbers[document] = next(self.document_counter)
        return document, is_old_format

    def replace(self, document, arguments):
        """Remplace dans tout le corps du document, et là seulement, comme Word. Renvoie le nombre d'occurrences."""
        return json.loads(self.order(document, "replace", json.dumps(translate(arguments))))

    def go_to_start(self, document):
        """Ramène la sélection au début du document."""
        self.order(document, "home")

    def find(self, document, arguments):
        """Cherche un texte à partir de la sélection, comme `Selection.Find` dans Word, et dit s'il est trouvé."""
        order = {"find": translate_search(arguments), "wraps": arguments.get("Wrap") == 1}
        return json.loads(self.order(document, "find", json.dumps(order)))

    def type(self, document, arguments):
        """Écrit un texte à la place de celui qu'une recherche vient de trouver, comme `Selection.TypeText` dans Word.

        Un texte vide ne change rien, où que soit la sélection. D'un texte trop long, Word n'écrit rien, sans le dire.
        """
        text = arguments["Text"]
        if is_longer(text, 32767):
            raise Refusal("not-compared", "Text dépasse 32 767 caractères")
        if text:
            self.order(document, "type", json.dumps({"paragraphs": re.split("\r\n|\r|\n", text)}))

    def check_compatibility_mode(self, document, mode):
        """Refuse un mode de compatibilité autre que celui du modèle : Word y ferait passer le document."""
        # 65535 demande le mode de Word 2013 et des suivants.
        if json.loads(self.order(document, "compatibility-mode")) != str(15 if mode == 65535 else mode):
            raise Refusal("not-compared", "CompatibilityMode")

    def save(self, document, extension, with_properties, for_printer=False):
        """Enregistre le document, qui reste ouvert et modifiable.

        Avec `for_printer`, refuse un PDF dont Windows n'imprimerait pas bien les pages.
        """
        missing_fonts = None
        if extension == "pdf":
            missing_fonts = json.loads(self.order(document, "check-printing"))
        settings = {"extension": extension, "with_properties": with_properties, "for_printer": for_printer}
        content = self.order(document, "save", json.dumps(settings))
        return SavedFile(content, extension, missing_fonts)

    def print(self, document, arguments):
        """Donne les pages à imprimer, et ce que l'imprimante doit en faire. L'appelant les lui envoie lui-même."""
        copies = read_copies(arguments.pop("Copies", 1))
        self.collate = bool(check(arguments, PRINT).get("Collate", self.collate))
        if arguments.get("Range") or arguments.get("PageType"):
            self.order(document, "check-page-numbers")
        pdf = self.save(document, "pdf", with_properties=False, for_printer=True)
        pages = choose_pages(arguments, json.loads(self.order(document, "count-pages")))
        return pdf._replace(print_settings={"copies": copies, "collate": self.collate, "pages": pages})

    def close(self, document):
        self.order(document, "close")
        del self.document_numbers[document]

    def quit(self):
        """Ferme tous les documents. Une panne du moteur sur l'un d'eux n'empêche ni les autres, ni de quitter."""
        self.quitted = True
        for document in list(self.document_numbers):
            with contextlib.suppress(Refusal):
                self.close(document)
        self.document_numbers.clear()


def create_session(name):
    """Crée une session, ou retrouve celle qui porte cet identifiant et n'a pas été quittée."""
    with sessions_lock:
        if name not in sessions or sessions[name].quitted:
            sessions[name] = Session()
        return sessions[name]


@contextlib.contextmanager
def session_of(path):
    """Donne la session que désigne le chemin d'une demande, ou None. Elle n'expire pas pendant cette demande."""
    match path.split("/"):
        case ["", "v1", "sessions", name, *_]:
            with sessions_lock:
                session = sessions.get(name)
                if session:
                    session.requests_in_progress += 1
        case _:
            session = None
    try:
        yield session
    finally:
        if session:
            with sessions_lock:
                session.requests_in_progress -= 1
                session.last_seen = time.monotonic()


def remove_silent_sessions():
    """Oublie les sessions sans demande depuis trop longtemps, et ferme leurs documents."""
    with sessions_lock:
        oldest = time.monotonic() - MAX_SILENCE_SECONDS
        silent = [name for name, one in sessions.items() if not one.requests_in_progress and one.last_seen < oldest]
        removed = [sessions.pop(name) for name in silent]
    for session in removed:
        # Une session quittée ne restait que pour répondre à une demande répétée.
        if not session.quitted:
            started = time.monotonic()
            session.perform(session.quit)
            log(operation="expire", session=session.number, result="ok", seconds=round(time.monotonic() - started, 3))


def watch_sessions():
    """Supprime sans relâche les sessions silencieuses."""
    while True:
        time.sleep(1)
        try:
            remove_silent_sessions()
        except Exception:
            log_unexpected_error()


class Handler(BaseHTTPRequestHandler):
    # Un poste éteint ne ferme pas ses connexions.
    timeout = MAX_SILENCE_SECONDS
    protocol_version = "HTTP/1.1"
    # Une demande illisible reçoit ainsi une réponse complète, avec son statut.
    default_request_version = "HTTP/1.1"
    # Sans cela, chaque réponse attend 40 ms ou plus sur une connexion gardée ouverte.
    disable_nagle_algorithm = True
    awaits_invitation = False

    def respond(self):
        """Exécute la demande et la note dans le journal, puis envoie la réponse."""
        started = time.monotonic()
        keys = ("operation", "session", "document", "bytes", "count", "missing_fonts", "repeated")
        self.entry = dict.fromkeys(keys)
        with contextlib.ExitStack() as self.until_answered:
            try:
                status, answer, result = 200, self.run(), "ok"
            except Refusal as refusal:
                status, answer, result = refusal.status, refusal.answer, refusal.name
                self.entry["missing_fonts"] = refusal.missing_fonts
            # L'état du service et les signes de vie reviennent sans cesse : seuls leurs échecs sont notés.
            if self.entry["operation"] not in ("health", "alive") or result != "ok":
                log(**self.entry, result=result, seconds=round(time.monotonic() - started, 3))
            self.send_answer(status, answer)

    do_GET = do_PUT = do_POST = respond

    def run(self):
        """Exécute la demande et renvoie la réponse. Une erreur imprévue devient un refus, noté dans le journal."""
        try:
            return self.route()
        except (Refusal, OSError):
            # Une OSError vient de la connexion : l'appelant est parti, ou n'a pas tout envoyé.
            raise
        except Exception:
            log_unexpected_error()
            raise Refusal("internal-error") from None

    def send_answer(self, status, answer):
        """Envoie la réponse : un document, ou un objet JSON."""
        print_settings = None
        if isinstance(answer, SavedFile):
            body, content_type = answer.content, CONTENT_TYPES[answer.extension]
            print_settings = answer.print_settings
        else:
            body, content_type = json.dumps(answer).encode(), "application/json"
        # send_response donnerait aussi la version de Python.
        self.send_response_only(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        if print_settings:
            self.send_header("Print-Settings", json.dumps(print_settings))
        if status == HTTPStatus.UNAUTHORIZED:
            self.send_header("WWW-Authenticate", "Bearer")
        if self.close_connection:
            self.send_header("Connection", "close")
        self.end_headers()
        # Par blocs, car le délai de la connexion vaut pour tout ce qu'écrit un même appel.
        shutil.copyfileobj(io.BytesIO(body), self.wfile)

    def send_error(self, code, *details):
        """Répond à ce que la bibliothèque standard refuse elle-même, sans citer la demande comme elle le ferait."""
        self.close_connection = True
        if code != HTTPStatus.NOT_IMPLEMENTED:
            # Demande illisible, donc sans opération ni jeton.
            self.command, self.headers = None, {}
        self.respond()

    def handle_expect_100(self):
        """N'invite pas encore l'appelant à envoyer son contenu : `read_content` le fait, une fois la demande admise."""
        self.awaits_invitation = True
        return True

    def finish(self):
        """Laisse l'appelant finir son envoi avant de fermer la connexion : fermer plus tôt lui cacherait la réponse."""
        deadline = time.monotonic() + 30
        with contextlib.suppress(OSError):
            self.connection.shutdown(socket.SHUT_WR)
            self.connection.settimeout(5)
            while time.monotonic() < deadline and self.connection.recv(65536):
                pass
        super().finish()

    def authorize(self):
        """Vérifie le jeton."""
        sent = self.headers.get("Authorization", "")
        if not hmac.compare_digest(sent.encode(), f"Bearer {TOKEN}".encode()):
            # Le contenu n'est pas lu : impossible de lire la demande suivante.
            self.close_connection = True
            raise Refusal("unauthorized")

    def read_content(self):
        """Lit le contenu de la demande, ou renvoie None s'il dépasse la taille permise."""
        # Un PUT ou un POST sans longueur a pu être coupé dans ses en-têtes, ce que la bibliothèque standard ne dit pas.
        length = self.headers.get("Content-Length", "" if self.command in ("PUT", "POST") else "0")
        if not re.fullmatch("[0-9]{1,18}", length) or "Transfer-Encoding" in self.headers:
            self.close_connection = True
            raise Refusal("invalid-request", "en-tête Content-Length attendu")
        if int(length) > MAX_CONTENT_SIZE:
            self.close_connection = True
            return None
        if self.awaits_invitation:
            self.awaits_invitation = False
            super().handle_expect_100()
        content = self.rfile.read(int(length))
        if len(content) < int(length):
            # Connexion coupée en plein envoi : l'appelant renverra sa demande, qui ne doit pas compter deux fois.
            raise ConnectionAbortedError
        return content

    def apply_once(self, operation, session, document, content):
        """Exécute une opération d'une session et renvoie la réponse, en complétant la ligne du journal."""
        self.entry["operation"] = operation
        if not session:
            raise Refusal("unknown-session")
        number, request_hash = self.headers.get("Operation-Number"), hash((self.path, content))
        # Une session ne traite qu'une demande à la fois : une demande répétée attend ici la fin de la première.
        with session.lock:
            self.entry.update(session=session.number, document=session.document_numbers.get(document))
            if session.has_received(number, request_hash):
                self.entry["repeated"] = True
            return session.apply_once(number, request_hash, lambda: self.apply(operation, session, document, content))

    def apply(self, operation, session, document, content):
        """Exécute une opération et renvoie la réponse, en complétant la ligne du journal."""
        if document is not None and document not in session.document_numbers:
            raise Refusal("unknown-document")
        if content is None:
            raise Refusal("document-too-large", "COMUTATOR_MAX_SIZE_MB")
        match operation:
            case "open":
                arguments = dict(urllib.parse.parse_qsl(self.path.partition("?")[2], keep_blank_values=True))
                document, is_old_format = session.open(content, check(arguments, OPEN))
                self.entry["document"] = session.document_numbers[document]
                return {"document": document, "old_format": is_old_format}
            case "replace":
                count = session.replace(document, check(read_arguments(content), REPLACE))
                self.entry["count"] = count
                return {"found": count > 0, "count": count}
            case "home":
                check(read_arguments(content), HOME)
                session.go_to_start(document)
                return {}
            case "find":
                return {"found": session.find(document, check(read_arguments(content), FIND))}
            case "type":
                session.type(document, check(read_arguments(content), TYPE))
                return {}
            case "save":
                arguments = read_arguments(content)
                extension = read_format(arguments)
                if mode := arguments.get("CompatibilityMode"):
                    session.check_compatibility_mode(document, mode)
                # SaveAs2 copie dans un PDF les propriétés du document. ExportAsFixedFormat ne le fait que sur demande.
                with_properties = arguments["method"] == "SaveAs2" or bool(arguments.get("IncludeDocProps"))
                file = session.save(document, extension, with_properties)
                self.entry.update(bytes=len(file.content), missing_fonts=file.missing_fonts)
                return file
            case "print":
                file = session.print(document, read_arguments(content))
                self.entry.update(bytes=len(file.content), missing_fonts=file.missing_fonts)
                return file
            case "close":
                check(read_arguments(content), CLOSE)
                session.close(document)
                return {}
            case "quit":
                check(read_arguments(content), CLOSE)
                session.quit()
                return {}
            case _:
                raise Refusal("not-compared", "opération inconnue")

    def check_version(self, announced):
        """Refuse une version d'adaptateur COM que le service ne garantit pas, et la note dans le journal."""
        if announced is None:
            # Un programme qui appelle l'API sans passer par l'adaptateur COM n'annonce rien : pas de contrôle.
            return
        self.entry["adapter_version"] = announced
        adapter = version_pair(announced)
        if adapter is None:
            raise Refusal("invalid-request", "version mal formée")
        if not accepts_adapter(adapter):
            update = "le service" if adapter > version_pair(VERSION) else "l'adaptateur COM"
            raise Refusal(
                "incompatible-version",
                f"le service est en {VERSION}, l'adaptateur en {announced} ; mettez à jour {update}",
            )

    def route(self):
        """Exécute la demande et renvoie la réponse, en complétant la ligne du journal."""
        if self.command == "GET" and self.path == "/v1/health":
            # Seule opération sans jeton. Un contenu éventuel n'est pas lu : impossible de lire la demande suivante.
            self.close_connection = True
            self.entry["operation"] = "health"
            try:
                call_engine("GET", "/", time.monotonic() + 5)
            except Refusal:
                raise Refusal("engine-failure") from None
            return {"ready": True, "version": VERSION}
        self.authorize()
        session = self.until_answered.enter_context(session_of(self.path))
        content = self.read_content()
        match self.command, self.path.split("/")[1:]:
            case "PUT", ["v1", "sessions", name]:
                self.entry["operation"] = "create"
                if content is None:
                    raise Refusal("document-too-large", "COMUTATOR_MAX_SIZE_MB")
                arguments = read_arguments(content)
                self.check_version(arguments.pop("version", None))
                check(arguments, CREATE)
                if not re.fullmatch("[0-9a-fA-F]{32,}", name):
                    raise Refusal("invalid-request", "identifiant de session trop court ou non hexadécimal")
                self.entry["session"] = create_session(name).number
                return {"version": VERSION}
            case "POST", ["v1", "sessions", _, "alive"]:
                self.entry["operation"] = "alive"
                if not session or session.quitted:
                    raise Refusal("unknown-session")
                # Sans attendre la fin de l'opération en cours, donc sans numéro.
                return {}
            case "POST", ["v1", "sessions", _, resource] if resource.partition("?")[0] == "documents":
                self.entry["bytes"] = int(self.headers["Content-Length"])
                return self.apply_once("open", session, None, content)
            case "POST", ["v1", "sessions", _, "documents", document, operation] if operation in DOCUMENT_OPERATIONS:
                return self.apply_once(operation, session, document, content)
            case "POST", ["v1", "sessions", _, "quit"]:
                return self.apply_once("quit", session, None, content)
            case "POST", ["v1", "sessions", _, *_]:
                return self.apply_once(None, session, None, content)
            case _:
                raise Refusal("not-compared", "opération inconnue")

    def log_message(self, *arguments):
        """N'écrit rien : la bibliothèque standard citerait le chemin, donc l'identifiant de session."""


class Server(ThreadingHTTPServer):
    # Au-delà de cette file d'attente, un appelant attend une seconde de plus, ou voit sa connexion coupée.
    request_queue_size = 1024

    def handle_error(self, *arguments):
        log_unexpected_error()


if __name__ == "__main__":
    logging.basicConfig(stream=sys.stdout, format="%(message)s", level=logging.INFO)
    log(event="start", version=VERSION)
    context = tls_context()
    if context is None and not may_serve_plaintext():
        address = os.environ.get("COMUTATOR_ADDRESS", "").strip()
        sys.exit(
            f"Sans certificat dans {TLS_DIR}, le service ne s'ouvre pas au réseau (COMUTATOR_ADDRESS={address!r}). "
            "Fournissez un certificat, ou réglez COMUTATOR_ALLOW_PLAINTEXT pour un site qui a déjà son relais chiffré."
        )
    # Avec les sessions, un redémarrage a fait oublier les documents. Un moteur en panne n'en a plus aucun.
    with contextlib.suppress(Refusal):
        call_engine("DELETE", "/", time.monotonic() + MAX_OPERATION_SECONDS)
    threading.Thread(target=watch_sessions, daemon=True).start()
    server = Server(("", 8080), Handler)
    if context is not None:
        server.socket = context.wrap_socket(server.socket, server_side=True)
    server.serve_forever()
