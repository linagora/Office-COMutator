"""Adaptateur moteur : garde un docbuilder allumé pour chaque document ouvert.

Il reçoit du proxy des ordres littéraux (ouvrir, remplacer dans le corps, enregistrer, fermer) et ne connaît
aucune règle de Word. Son conteneur n'a pas de réseau : il écoute en HTTP sur un socket Unix.
"""

import contextlib
import datetime
import io
import json
import os
import secrets
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import traceback
import zipfile
from http.server import BaseHTTPRequestHandler
from pathlib import Path
from socketserver import ThreadingMixIn, UnixStreamServer
from xml.parsers import expat

DOCBUILDER = "/opt/engine/server/FileConverter/bin/docbuilder"
SOCKET = Path("/run/comutator/engine.sock")
TIMEOUT_SECONDS = 60
ANSWER_PREFIX = b"COMUTATOR:"
LOOP = Path(__file__).with_name("document.js").read_text(encoding="utf-8").replace("\n", " ")

# Le corps désigne un en-tête ou un pied de page par l'identifiant de sa relation, et les notes par son type.
NOTES = {"footnoteReference": "footnotes", "endnoteReference": "endnotes"}
LINKS = {"Relationship", "Default", "Override", "headerReference", "footerReference", *NOTES}

documents = {}


class CorruptedTemplate(Exception):
    """Le modèle ne peut pas être ouvert, ou pas sans perdre du texte."""


class Unsupported(Exception):
    """Le moteur ne rendrait pas le même document que Word. Le message dit pourquoi."""


class EngineFailure(Exception):
    """Le moteur s'est arrêté, n'a pas répondu à temps ou n'a pas pu enregistrer."""


def is_sound(docx):
    """Vérifie que chaque partie d'un DOCX est lisible, et que le corps et le texte auquel il renvoie sont présents.

    Les deux moteurs ouvrent sans erreur un DOCX abîmé, avec un document vide ou incomplet, et annoncent un
    enregistrement réussi quand la mémoire a manqué pour écrire le fichier. Le contrôle se fait ici et non
    dans le proxy, car seul ce conteneur isolé lit le contenu des documents.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(docx)) as archive:
            if archive.testzip():
                return False
            parts = {}
            for name in archive.namelist():
                if name.endswith((".xml", ".rels")):
                    with archive.open(name) as part:
                        parts[name] = read_links(part)
        body = targets(parts, "")["officeDocument"]
        types = {
            link.get("PartName") or link["Extension"]: link["ContentType"]
            for _, link in parts["[Content_Types].xml"][1:]
        }
        # Un modèle de Word (DOTX) ou un document à macros (DOCM) a le même contenu, mais un autre type.
        if not types.get(f"/{body}", types.get("xml", "")).endswith(".document.main+xml"):
            return False
        (root, _), *references = parts[body]
        linked = targets(parts, body)
        return root == "document" and all(linked[NOTES.get(name, link["id"])] in parts for name, link in references)
    except Exception:  # Archive, compression, chiffrement, XML, relation absente : tout échec de lecture se vaut.
        return False


def read_links(part):
    """Lit tout le XML d'une partie. Renvoie le nom et les attributs de sa racine, puis de chacun de ses renvois."""
    links = []

    def start(name, attributes):
        name = name.rpartition(" ")[2]
        if not links or name in LINKS:
            links.append((name, {key.rpartition(" ")[2]: value for key, value in attributes.items()}))

    parser = expat.ParserCreate(namespace_separator=" ")
    parser.StartElementHandler = start
    parser.ParseFile(part)
    return links


def targets(parts, name):
    """Renvoie les parties auxquelles une partie est reliée, par identifiant et par type de relation."""
    folder, file = os.path.split(name)
    found = {}
    for _, relation in parts.get(os.path.join(folder, "_rels", file + ".rels"), [])[1:]:
        target = os.path.normpath(os.path.join("/", folder, relation["Target"])).lstrip("/")
        found[relation["Id"]] = found[relation["Type"].rpartition("/")[2]] = target
    return found


class Document:
    """Un document ouvert : son processus docbuilder et son dossier temporaire."""

    def __init__(self):
        self.folder = Path(tempfile.mkdtemp())
        self.process = None
        self.commands = 0

    def open(self, template):
        if not is_sound(template):
            raise CorruptedTemplate
        source, script = self.folder / "source.docx", self.folder / "script"
        source.write_bytes(template)
        script.write_text(f'builder.OpenFile("{source}", "");\n{LOOP}("{self.folder}");\n', encoding="utf-8")
        self.process = subprocess.Popen(
            [DOCBUILDER, script],
            cwd=self.folder,
            env={"TMPDIR": str(self.folder)},
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            start_new_session=True,
        )
        try:
            self.answer()
        except EngineFailure:
            # docbuilder s'arrête de lui-même quand il ne sait pas lire le modèle.
            if self.process.returncode > 0:
                raise CorruptedTemplate from None
            raise

    def answer(self):
        """Attend la réponse du moteur."""
        deadline = threading.Timer(TIMEOUT_SECONDS, self.kill)
        deadline.start()
        try:
            for line in self.process.stdout:
                if line.startswith(ANSWER_PREFIX):
                    return json.loads(line.removeprefix(ANSWER_PREFIX))
            self.process.wait()
        finally:
            deadline.cancel()
        raise EngineFailure

    def ask(self, *command):
        """Envoie une commande, écrite puis renommée pour que le moteur ne la lise jamais à moitié."""
        self.commands += 1
        draft = self.folder / "draft"
        draft.write_text(json.dumps(command), encoding="ascii")
        draft.rename(self.folder / f"{self.commands}.json")
        return self.answer()

    def replace(self, find, paragraphs, reuses_text):
        """Remplace dans le corps, et renvoie le nombre d'occurrences.

        `find` donne, pour chaque position, les caractères acceptés. `reuses_text` dit que la valeur reprend le texte
        trouvé. Si le moteur ne sait pas donner le même document que Word, il ne touche à rien et dit pourquoi.
        """
        answer = self.ask("replace", find, paragraphs, reuses_text, secrets.token_hex(16).upper())
        if isinstance(answer, str):
            raise Unsupported(answer)
        return answer

    def save(self):
        output = self.folder / "output.docx"
        # Si le moteur n'écrit rien, le fichier précédent ne doit pas passer pour le nouveau.
        output.unlink(missing_ok=True)
        self.ask("save", str(output))
        docx = output.read_bytes()
        if not is_sound(docx):
            raise EngineFailure
        return docx

    def kill(self):
        """Arrête docbuilder, et x2t qu'il lance pour ouvrir et enregistrer."""
        with contextlib.suppress(ProcessLookupError):
            os.killpg(self.process.pid, signal.SIGKILL)

    def close(self):
        if self.process:
            self.kill()
            self.process.wait()
        shutil.rmtree(self.folder)


def close(name):
    """Ferme un document, s'il est encore ouvert."""
    if document := documents.pop(name, None):
        document.close()


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        """Dit que l'adaptateur moteur est prêt."""
        self.reply(200)

    def do_POST(self):
        content = self.rfile.read(int(self.headers["Content-Length"]))
        _, name, action = self.path.split("/")
        try:
            status, answer = 200, self.act(name, action, content)
        except KeyError:
            status, answer = 404, b""
        except Unsupported as error:
            status, answer = 501, str(error).encode()
        except (CorruptedTemplate, EngineFailure, OSError) as error:
            # Le moteur attend peut-être encore une commande qui n'a pas pu être écrite.
            close(name)
            status, answer = 422 if isinstance(error, CorruptedTemplate) else 502, b""
        self.reply(status, answer)

    def act(self, name, action, content):
        match action:
            case "open":
                documents[name] = Document()
                documents[name].open(content)
            case "replace":
                return json.dumps(documents[name].replace(**json.loads(content))).encode()
            case "save":
                return documents[name].save()
            case "close":
                close(name)
        return b""

    def reply(self, status, content=b""):
        self.send_response(status)
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def log_message(self, *arguments):
        """N'écrit rien : la bibliothèque standard citerait le chemin, donc l'identifiant du document."""


class Server(ThreadingMixIn, UnixStreamServer):
    daemon_threads = True

    def handle_error(self, *arguments):
        """Note le type et l'endroit d'une erreur imprévue, sans son message, qui peut citer un document."""
        error = sys.exception()
        frames = traceback.extract_tb(error.__traceback__)
        entry = {
            "time": datetime.datetime.now(datetime.UTC).isoformat(timespec="milliseconds"),
            "error": type(error).__name__,
            "at": [f"{frame.filename}:{frame.lineno}" for frame in frames],
        }
        print(json.dumps(entry), flush=True)


if __name__ == "__main__":
    SOCKET.unlink(missing_ok=True)
    Server(str(SOCKET), Handler).serve_forever()
