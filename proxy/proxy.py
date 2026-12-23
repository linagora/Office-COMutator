"""Proxy : le service que l'adaptateur COM appelle à la place de Word.

Il tient les sessions, applique les règles de Word et donne au moteur des ordres littéraux.
"""

import contextlib
import datetime
import hmac
import http.client
import itertools
import json
import logging
import os
import re
import secrets
import socket
import sys
import threading
import time
import traceback
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

TOKEN = os.environ.get("COMUTATOR_TOKEN", "")
ENGINE_SOCKET = "/run/comutator/engine.sock"
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

# Seules demandes acceptées : celles qui ont été comparées à Word, avec les valeurs de chaque argument ou leur motif.
# Toute autre pourrait donner un document faux sans le dire.
CREATE = {"application": ["word"]}
# Ni code « ^ », ni caractère de contrôle, ni caractère interdit en XML.
TEXT = r"[^\^\x00-\x1f\ud800-\udfff\ufffe\uffff]"
REPLACE = {
    # Lettres latines et ponctuation : pour elles seules, on sait ce que Word trouve d'autre. Exclus : « ^ », les
    # guillemets droits, dont la recherche varie selon leur voisinage, et U+2011, que le moteur prend pour « - ».
    "FindText": re.compile("[ !#-\\]_-~\u00a0-\u017f\u2010\u2012-\u2027\u2030-\u205e€]{1,255}"),
    "MatchCase": [True, False],
    "MatchWholeWord": [False],
    "MatchWildcards": [False],
    "MatchSoundsLike": [False],
    "MatchAllWordForms": [False],
    "Forward": [True],
    "Wrap": [0],
    "Format": [False],
    # Codes « ^ », tabulation, \n, \v (saut de ligne de Word) et \r n'ont été comparés que dans la valeur.
    "ReplaceWith": re.compile(rf"(?:{TEXT}|[\^\t\n\v\r])*"),
    "Replace": [2],
}
SAVE = {"method": ["SaveAs2"], "FileFormat": [12]}
CLOSE = {"SaveChanges": [0]}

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
    "corrupted-template": (422, "0x800A1401", "Le modèle est corrompu, ou n'est pas un DOCX."),
    "value-too-long": (422, "0x800A16DE", "La valeur dépasse 255 caractères."),
    "not-compared": (501, "0x80004001", "Demande refusée, faute de garantie d'un résultat identique à Word : {}."),
    "engine-failure": (502, "0x80004005", "Le moteur a échoué ou ne répond pas."),
}

sessions = {}
# Le journal désigne une session par son numéro, car son identifiant donne accès aux documents.
session_counter = itertools.count(1)


def log(**entry):
    """Écrit une ligne du journal. Rien de ce qu'envoie l'appelant n'y figure, sauf la taille d'un modèle."""
    now = datetime.datetime.now(datetime.UTC).isoformat(timespec="milliseconds")
    logging.info(json.dumps({"time": now, **{name: value for name, value in entry.items() if value is not None}}))


class Refusal(Exception):
    """Une demande refusée, avec l'une des erreurs ci-dessus."""

    def __init__(self, name, detail=""):
        self.name = name
        self.status, code, message = ERRORS[name]
        self.answer = {"error": {"id": name, "code": code, "message": message.format(detail)}}


class EngineConnection(http.client.HTTPConnection):
    def connect(self):
        self.sock = socket.socket(socket.AF_UNIX)
        self.sock.connect(ENGINE_SOCKET)


def call_engine(method, path, content=b""):
    """Transmet un ordre à l'adaptateur moteur et renvoie sa réponse."""
    with contextlib.closing(EngineConnection("engine")) as connection:
        try:
            connection.request(method, path, content)
            response = connection.getresponse()
            answer = response.read()
        except (OSError, http.client.HTTPException):
            raise Refusal("engine-failure") from None
    match response.status:
        case 200:
            return answer
        case 422:
            raise Refusal("corrupted-template")
        case 501:
            raise Refusal("not-compared", answer.decode())
        case _:
            raise Refusal("engine-failure")


def check(content, compared):
    """Renvoie les arguments d'une demande, ou refuse en le nommant celui qui n'a pas été comparé à Word."""
    try:
        arguments = json.loads(content)
    # RecursionError : trop de niveaux imbriqués.
    except (ValueError, RecursionError):
        arguments = None
    if not isinstance(arguments, dict):
        raise Refusal("invalid-request", "objet JSON attendu")
    for name in {**compared, **arguments}:
        value, expected = arguments.get(name), compared.get(name, [])
        if isinstance(expected, re.Pattern):
            accepted = isinstance(value, str) and expected.fullmatch(value)
        else:
            accepted = value in expected
        if not accepted:
            raise Refusal("not-compared", name)
    return arguments


def translate(arguments):
    """Traduit les arguments de `Find.Execute` en ordre littéral pour le moteur, selon les règles de Word."""
    text, value, match_case = arguments["FindText"], arguments["ReplaceWith"], arguments["MatchCase"]
    if not match_case and not CASELESS.fullmatch(text):
        raise Refusal("not-compared", "MatchCase")
    # Word mesure la valeur en UTF-16, avant de l'interpréter : un emoji compte pour deux caractères.
    if len(value.encode("utf-16-le")) > 2 * 255:
        raise Refusal("value-too-long")
    find = [found_by(character, match_case) for character in text]
    codes = {"^p": "\r", "^^": "^"}
    # « ^& » reprend le texte trouvé, pas le texte cherché : « - » trouve aussi le trait d'union insécable de Word.
    if match_case and max(map(len, find)) == 1 and "-" not in text:
        codes["^&"] = text
    used = CODE.findall(value)
    if not set(used) <= set(codes):
        raise Refusal("not-compared", "ReplaceWith")
    paragraphs = CODE.sub(lambda code: codes[code[0]], value).split("\r")
    return {"find": find, "paragraphs": paragraphs, "reuses_text": "^&" in used}


def found_by(character, match_case):
    """Renvoie les caractères que Word trouve quand il cherche celui-ci."""
    found = character + LOOKALIKES.get(character, "")
    if match_case:
        return found
    forms = [form for one in found for form in (one, one.lower(), one.upper())]
    return "".join(dict.fromkeys(form for form in forms if len(form) == 1))


class Session:
    """Une instance de Word, telle que la voit l'application cliente."""

    def __init__(self):
        self.number = next(session_counter)
        self.lock = threading.Lock()
        self.document_numbers = {}
        self.document_counter = itertools.count(1)

    def open(self, template):
        """Ouvre un document et renvoie son identifiant."""
        document = secrets.token_hex(16)
        call_engine("POST", f"/{document}/open", template)
        self.document_numbers[document] = next(self.document_counter)
        return document

    def replace(self, document, arguments):
        """Remplace dans le corps du document seulement, comme `Document.Content.Find` dans Word.

        Renvoie le nombre d'occurrences.
        """
        return json.loads(call_engine("POST", f"/{document}/replace", json.dumps(translate(arguments))))

    def save(self, document):
        return call_engine("POST", f"/{document}/save")

    def close(self, document):
        call_engine("POST", f"/{document}/close")
        del self.document_numbers[document]

    def quit(self):
        """Ferme tous les documents. Une panne du moteur sur l'un d'eux n'empêche ni les autres, ni de quitter."""
        for document in list(self.document_numbers):
            with contextlib.suppress(Refusal):
                self.close(document)


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    # Une demande illisible reçoit ainsi une réponse complète, avec son statut.
    default_request_version = "HTTP/1.1"
    # Sans cela, chaque réponse attend 40 ms ou plus sur une connexion gardée ouverte.
    disable_nagle_algorithm = True

    def respond(self):
        """Exécute la demande et la note dans le journal, puis envoie la réponse."""
        started = time.monotonic()
        self.entry = dict.fromkeys(("operation", "session", "document", "bytes", "count"))
        try:
            status, answer, result = 200, self.route(), "ok"
        except Refusal as refusal:
            status, answer, result = refusal.status, refusal.answer, refusal.name
        # Docker demande sans cesse l'état du service : seuls les échecs sont notés.
        if (self.entry["operation"], result) != ("health", "ok"):
            log(**self.entry, result=result, seconds=round(time.monotonic() - started, 3))
        body, kind = (answer, DOCX) if isinstance(answer, bytes) else (json.dumps(answer).encode(), "application/json")
        # send_response donnerait aussi la version de Python.
        self.send_response_only(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        if status == HTTPStatus.UNAUTHORIZED:
            self.send_header("WWW-Authenticate", "Bearer")
        if self.close_connection:
            self.send_header("Connection", "close")
        self.end_headers()
        self.wfile.write(body)

    do_GET = do_PUT = do_POST = respond

    def send_error(self, code, *details):
        """Répond à ce que la bibliothèque standard refuse elle-même, sans citer la demande comme elle le ferait."""
        self.close_connection = True
        if code != HTTPStatus.NOT_IMPLEMENTED:
            # Demande illisible, donc sans opération ni jeton.
            self.command, self.headers = None, {}
        self.respond()

    def authorize_and_read(self):
        """Vérifie le jeton et lit le contenu de la demande, dont la longueur doit être annoncée."""
        allowed = hmac.compare_digest(self.headers.get("Authorization", "").encode(), f"Bearer {TOKEN}".encode())
        length = self.headers.get("Content-Length", "0")
        if not length.isdecimal() or "Transfer-Encoding" in self.headers:
            # Sans savoir où s'arrête cette demande, impossible de lire la suivante.
            self.close_connection = True
            raise Refusal("invalid-request", "en-tête Content-Length attendu") if allowed else Refusal("unauthorized")
        length = int(length)
        if allowed:
            return self.rfile.read(length)
        # L'appelant ne lit la réponse qu'après avoir tout envoyé : le contenu est lu, sans être gardé.
        while length and (block := self.rfile.read(min(length, 65536))):
            length -= len(block)
        raise Refusal("unauthorized")

    @contextlib.contextmanager
    def reserve(self, name, document=None):
        """Réserve une session, qui ne traite qu'une demande à la fois, et note son numéro et celui du document."""
        session = sessions.get(name)
        if not session:
            raise Refusal("unknown-session")
        with session.lock:
            # Quittée pendant l'attente.
            if sessions.get(name) is not session:
                raise Refusal("unknown-session")
            self.entry.update(session=session.number, document=session.document_numbers.get(document))
            if document is not None and document not in session.document_numbers:
                raise Refusal("unknown-document")
            yield session

    def route(self):
        """Exécute la demande et renvoie la réponse, en complétant la ligne du journal."""
        if self.command == "GET" and self.path == "/v1/health":
            # Seule opération sans jeton. Un contenu éventuel n'est pas lu : impossible de lire la demande suivante.
            self.close_connection = True
            self.entry["operation"] = "health"
            call_engine("GET", "/")
            return {"ready": True}
        content = self.authorize_and_read()
        match self.command, self.path.split("/")[1:]:
            case "PUT", ["v1", "sessions", name]:
                self.entry["operation"] = "create"
                check(content, CREATE)
                if not re.fullmatch("[0-9a-fA-F]{32,}", name):
                    raise Refusal("invalid-request", "identifiant de session trop court ou non hexadécimal")
                session = sessions.get(name) or sessions.setdefault(name, Session())
                self.entry["session"] = session.number
                return {}
            case "POST", ["v1", "sessions", name, "documents"]:
                self.entry.update(operation="open", bytes=len(content))
                with self.reserve(name) as session:
                    document = session.open(content)
                    self.entry["document"] = session.document_numbers[document]
                    return {"document": document}
            case "POST", ["v1", "sessions", name, "documents", document, "replace"]:
                self.entry["operation"] = "replace"
                with self.reserve(name, document) as session:
                    count = session.replace(document, check(content, REPLACE))
                    self.entry["count"] = count
                    return {"found": count > 0, "count": count}
            case "POST", ["v1", "sessions", name, "documents", document, "save"]:
                self.entry["operation"] = "save"
                with self.reserve(name, document) as session:
                    check(content, SAVE)
                    docx = session.save(document)
                    self.entry["bytes"] = len(docx)
                    return docx
            case "POST", ["v1", "sessions", name, "documents", document, "close"]:
                self.entry["operation"] = "close"
                with self.reserve(name, document) as session:
                    check(content, CLOSE)
                    session.close(document)
                    return {}
            case "POST", ["v1", "sessions", name, "quit"]:
                self.entry["operation"] = "quit"
                with self.reserve(name) as session:
                    check(content, CLOSE)
                    del sessions[name]
                    session.quit()
                    return {}
            case _:
                raise Refusal("not-compared", "opération inconnue")

    def log_message(self, *arguments):
        """N'écrit rien : la bibliothèque standard citerait le chemin, donc l'identifiant de session."""


class Server(ThreadingHTTPServer):
    def handle_error(self, *arguments):
        """Note le type et l'endroit d'une erreur imprévue, sans son message, qui peut citer une demande."""
        error = sys.exception()
        frames = traceback.extract_tb(error.__traceback__)
        log(error=type(error).__name__, at=[f"{frame.filename}:{frame.lineno}" for frame in frames])


if __name__ == "__main__":
    if not re.fullmatch("[!-~]{32,}", TOKEN):
        sys.exit("COMUTATOR_TOKEN doit compter au moins 32 caractères, sans espace ni accent : voir README.md.")
    logging.basicConfig(stream=sys.stdout, format="%(message)s", level=logging.INFO)
    Server(("", 8080), Handler).serve_forever()
