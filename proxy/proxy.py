"""Proxy : le service que l'adaptateur COM appelle à la place de Word.

Il tient les sessions, applique les règles de Word et donne au moteur des ordres littéraux.
"""

import contextlib
import hmac
import http.client
import json
import os
import re
import secrets
import socket
import sys
import threading
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

TOKEN = os.environ.get("COMUTATOR_TOKEN", "")
ENGINE_SOCKET = "/run/comutator/engine.sock"
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

# Seules demandes acceptées : celles qui ont été comparées à Word, avec la valeur de chaque argument.
# Toute autre pourrait donner un document faux sans le dire.
CREATE = {"application": "word"}
# Ni code « ^ », ni caractère de contrôle, ni caractère interdit en XML.
TEXT = r"[^\^\x00-\x1f\ud800-\udfff\ufffe\uffff]"
REPLACE = {
    "FindText": re.compile(TEXT + "{1,255}"),
    "MatchCase": True,
    "MatchWholeWord": False,
    "MatchWildcards": False,
    "MatchSoundsLike": False,
    "MatchAllWordForms": False,
    "Forward": True,
    "Wrap": 0,
    "Format": False,
    # Tabulation, \n et \v (saut de ligne de Word) n'ont été comparés que dans la valeur.
    "ReplaceWith": re.compile(rf"(?:{TEXT}|[\t\n\v]){{0,255}}"),
    "Replace": 2,
}
SAVE = {"method": "SaveAs2", "FileFormat": 12}
CLOSE = {"SaveChanges": 0}

# Identifiant stable, statut HTTP, code transmis à l'application cliente, message.
ERRORS = {
    "invalid-request": (400, "0x80070057", "Demande mal formée : {}."),
    "unauthorized": (401, "0x80070005", "Jeton absent ou faux."),
    "unknown-session": (404, "0x800706BA", "La session n'existe pas, ou elle a été quittée."),
    "unknown-document": (404, "0x80010108", "Le document n'existe pas dans cette session, ou il a été fermé."),
    "corrupted-template": (422, "0x800A1401", "Le modèle est corrompu, ou n'est pas un DOCX."),
    "not-compared": (501, "0x80004001", "Demande jamais comparée à Word, donc refusée : {}."),
    "engine-failure": (502, "0x80004005", "Le moteur a échoué ou ne répond pas."),
}

sessions = {}


class Refusal(Exception):
    """Une demande refusée, avec l'une des erreurs ci-dessus."""

    def __init__(self, name, detail=""):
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
    if response.status != 200:
        raise Refusal("corrupted-template" if response.status == 422 else "engine-failure")
    return answer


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
        value, expected = arguments.get(name), compared.get(name)
        if isinstance(expected, re.Pattern):
            accepted = isinstance(value, str) and expected.fullmatch(value)
        else:
            accepted = value == expected
        if not accepted:
            raise Refusal("not-compared", name)
    return arguments


class Session:
    """Une instance de Word, telle que la voit l'application cliente."""

    def __init__(self):
        self.lock = threading.Lock()
        self.documents = set()

    def order(self, document, action, content=b""):
        """Donne un ordre au moteur, si le document est ouvert dans cette session."""
        if document not in self.documents:
            raise Refusal("unknown-document")
        return call_engine("POST", f"/{document}/{action}", content)

    def open(self, template):
        document = secrets.token_hex(16)
        call_engine("POST", f"/{document}/open", template)
        self.documents.add(document)
        return {"document": document}

    def replace(self, document, find, value):
        """Remplace dans le corps du document seulement, comme `Document.Content.Find` dans Word."""
        count = json.loads(self.order(document, "replace", json.dumps({"find": find, "value": value})))
        return {"found": count > 0, "count": count}

    def save(self, document):
        return self.order(document, "save")

    def close(self, document):
        self.order(document, "close")
        self.documents.remove(document)
        return {}

    def quit(self):
        """Ferme tous les documents. Une panne du moteur sur l'un d'eux n'empêche ni les autres, ni de quitter."""
        for document in self.documents:
            with contextlib.suppress(Refusal):
                self.order(document, "close")
        return {}


@contextlib.contextmanager
def reserve(name):
    """Réserve une session, qui ne traite qu'une demande à la fois."""
    session = sessions.get(name, Session())
    with session.lock:
        # Session inconnue, ou quittée pendant l'attente.
        if sessions.get(name) is not session:
            raise Refusal("unknown-session")
        yield session


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    # Une demande illisible reçoit ainsi une réponse complète, avec son statut.
    default_request_version = "HTTP/1.1"
    # Sans cela, chaque réponse attend 40 ms ou plus sur une connexion gardée ouverte.
    disable_nagle_algorithm = True

    def respond(self):
        try:
            status, answer = 200, self.route()
        except Refusal as refusal:
            status, answer = refusal.status, refusal.answer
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

    def route(self):
        """Exécute la demande et renvoie la réponse."""
        if self.command == "GET" and self.path == "/v1/health":
            # Seule opération sans jeton. Un contenu éventuel n'est pas lu : impossible de lire la demande suivante.
            self.close_connection = True
            call_engine("GET", "/")
            return {"ready": True}
        content = self.authorize_and_read()
        match self.command, self.path.split("/")[1:]:
            case "PUT", ["v1", "sessions", name]:
                check(content, CREATE)
                if not re.fullmatch("[0-9a-fA-F]{32,}", name):
                    raise Refusal("invalid-request", "identifiant de session trop court ou non hexadécimal")
                sessions.setdefault(name, Session())
                return {}
            case "POST", ["v1", "sessions", name, "documents"]:
                with reserve(name) as session:
                    return session.open(content)
            case "POST", ["v1", "sessions", name, "documents", document, "replace"]:
                arguments = check(content, REPLACE)
                with reserve(name) as session:
                    return session.replace(document, arguments["FindText"], arguments["ReplaceWith"])
            case "POST", ["v1", "sessions", name, "documents", document, "save"]:
                check(content, SAVE)
                with reserve(name) as session:
                    return session.save(document)
            case "POST", ["v1", "sessions", name, "documents", document, "close"]:
                check(content, CLOSE)
                with reserve(name) as session:
                    return session.close(document)
            case "POST", ["v1", "sessions", name, "quit"]:
                check(content, CLOSE)
                with reserve(name) as session:
                    del sessions[name]
                    return session.quit()
            case _:
                raise Refusal("not-compared", "opération inconnue")

    def log_message(self, *arguments):
        """Aucun journal : le chemin contient l'identifiant de session."""


if __name__ == "__main__":
    if not re.fullmatch("[!-~]{32,}", TOKEN):
        sys.exit("COMUTATOR_TOKEN doit compter au moins 32 caractères, sans espace ni accent : voir README.md.")
    ThreadingHTTPServer(("", 8080), Handler).serve_forever()
