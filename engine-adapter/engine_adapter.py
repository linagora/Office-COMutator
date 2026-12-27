"""Adaptateur moteur : garde un docbuilder allumé pour chaque document ouvert.

Il reçoit du proxy des ordres littéraux : ouvrir, remplacer dans le corps, ramener la sélection au début, chercher à
partir d'elle, écrire à sa place, dire le mode de compatibilité, contrôler avant d'imprimer, enregistrer, fermer. Les
règles de Word restent dans le proxy. Seul à lire les documents, l'adaptateur moteur refuse ceux que le moteur ne
rendrait pas comme Word. Son conteneur n'a pas de réseau : il écoute en HTTP sur un socket Unix.
"""

import contextlib
import datetime
import functools
import json
import os
import re
import secrets
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import traceback
import urllib.parse
from http.server import BaseHTTPRequestHandler
from pathlib import Path
from socketserver import ThreadingMixIn, UnixStreamServer

from checks import TooLarge, Unsupported, is_sound_pdf, read_kind
from drawings import read_drawings
from fields import NOT_IN_DATES, body_dates, check_new_document, expand_simple_fields
from fonts import SYMBOL_FONTS, check_characters, read_index
from groups import grouped_text
from parts import as_docx, with_parts
from printing import check_template
from settings import read_compatibility_mode
from web_hidden import check_web_hidden, read_web_hidden
from xml_data import put_back, set_aside


def read_number(name):
    """Lit un réglage, ou arrête le démarrage en disant quelle règle il enfreint."""
    value = os.environ.get(name, "")
    if not re.fullmatch("[1-9][0-9]{0,5}", value):
        sys.exit(f"{name} doit être un nombre entier de 1 à 999999 : voir README.md.")
    return int(value)


DOCBUILDER = "/opt/engine/server/FileConverter/bin/docbuilder"
BLANK_TEMPLATE = Path("/opt/engine/new.docx")
FONT_INDEX = Path("/run/fonts")
SOCKET = Path("/run/comutator/engine.sock")
MAX_DOCUMENTS = read_number("COMUTATOR_MAX_DOCUMENTS")
MAX_UNPACKED_SIZE = read_number("COMUTATOR_MAX_UNPACKED_SIZE_MB") * 2**20
ANSWER_PREFIX = b"COMUTATOR:"
LOOP = Path(__file__).with_name("document.js").read_text(encoding="utf-8").replace("\n", " ")

documents = {}
documents_lock = threading.Lock()
# Un second moteur pour chaque document ouvert ne tiendrait pas en mémoire.
second_engines = threading.Semaphore(4)
installed_fonts = {}


class TooManyDocuments(Exception):
    """Il ne reste aucune place pour un document de plus."""


class UnknownDocument(Exception):
    """Le document n'est pas ouvert, par exemple parce que l'adaptateur moteur a redémarré."""


class CorruptedTemplate(Exception):
    """Le modèle ne peut pas être ouvert, ou pas sans perdre du texte."""


class WrongExtension(Exception):
    """L'extension du modèle annonce autre chose que ce qu'il contient."""


class EngineFailure(Exception):
    """Le moteur s'est arrêté ou n'a pas pu enregistrer."""


def launch(docx, *parameters, process_group=0):
    """Lance un moteur dans le dossier de ce DOCX : il l'ouvre, puis exécute document.js avec ces paramètres.

    Il rejoint un groupe de processus, ou en forme un avec x2t, qu'il lance pour ouvrir et enregistrer.
    """
    script, parameters = docx.with_name("script"), ", ".join(map(json.dumps, (sorted(SYMBOL_FONTS), *parameters)))
    script.write_text(f'builder.OpenFile("{docx}", "");\n{LOOP}({parameters});\n', encoding="utf-8")
    return subprocess.Popen(
        [DOCBUILDER, script],
        cwd=docx.parent,
        env={"TMPDIR": str(docx.parent)},
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL,
        process_group=process_group,
    )


def read_answer(process):
    """Attend la réponse d'un moteur. Si elle tarde trop, le proxy fait fermer le document, donc arrêter le moteur.

    Lève `Unsupported` si c'est un texte : la raison de n'avoir rien fait.
    """
    for line in process.stdout:
        if line.startswith(ANSWER_PREFIX):
            answer = json.loads(line.removeprefix(ANSWER_PREFIX))
            if isinstance(answer, str):
                raise Unsupported(answer)
            return answer
    process.wait()
    raise EngineFailure


def new_marker():
    """Tire un texte absent du document, qui y tient la place d'une valeur en cours d'écriture."""
    return secrets.token_hex(16).upper()


class Document:
    """Un document ouvert : son processus docbuilder et son dossier temporaire."""

    def __init__(self):
        self.folder = Path(tempfile.mkdtemp())
        self.template = self.folder / "template.docx"
        self.drawings = None
        self.xml_data = []
        self.process = None
        self.process_lock = threading.Lock()
        self.commands = 0

    def open(self, template, is_new=False):
        self.drawings = read_drawings(template)
        stand_ins, self.xml_data = set_aside(template)
        self.template.write_bytes(with_parts(template, expand_simple_fields(template) | stand_ins))
        dates = body_dates(template)
        # Si le document est fermé avant ce lancement, son dossier n'existe plus, et le lancement échoue.
        with self.process_lock:
            self.process = launch(self.template, str(self.folder), dates, NOT_IN_DATES, is_new)
        try:
            read_answer(self.process)
        except EngineFailure:
            # docbuilder s'arrête de lui-même quand il ne sait pas lire le modèle.
            if self.process.returncode > 0:
                raise CorruptedTemplate from None
            raise

    @functools.cached_property
    def web_hidden(self):
        return read_web_hidden(self.template)

    def ask(self, *command):
        """Envoie une commande, écrite puis renommée pour que le moteur ne la lise jamais à moitié."""
        self.commands += 1
        draft = self.folder / "draft"
        draft.write_text(json.dumps(command), encoding="ascii")
        draft.rename(self.folder / f"{self.commands}.json")
        return read_answer(self.process)

    def replace(self, find, paragraphs, reuses_text, from_selection):
        """Remplace dans le corps, et renvoie le nombre d'occurrences.

        `find` donne, pour chaque position, les caractères acceptés. `reuses_text` dit que la valeur reprend le texte
        trouvé, et `from_selection` que la sélection doit être au début du corps. Si le moteur ne sait pas donner le
        même document que Word, il ne touche à rien et dit pourquoi.
        """
        if from_selection:
            check_web_hidden(self.web_hidden, find)
        return self.ask("replace", find, paragraphs, reuses_text, from_selection, new_marker())

    def go_to_start(self):
        """Ramène la sélection au début du corps."""
        self.ask("goToStart")

    def find(self, find, wraps):
        """Cherche un texte à partir de la sélection, et dit s'il est trouvé : il devient alors la sélection.

        `wraps` demande de reprendre au début du corps une fois la fin atteinte.
        """
        check_web_hidden(self.web_hidden, find)
        return self.ask("findNext", find, wraps)

    def type(self, paragraphs):
        """Écrit une valeur à la place de la sélection, qui passe juste après. Mêmes refus que pour un remplacement."""
        self.ask("type", paragraphs, new_marker())

    def check_printing(self):
        """Lève `Unsupported` si le PDF ne serait pas celui de Word. Renvoie les polices qui lui manqueront."""
        check_template(self.template)
        # Un remplacement ne change ni un dessin, ni une formule, ni un groupe.
        printed = [self.drawings.printed, self.ask("charactersByFont"), self.read_groups()]
        missing = check_characters([pair for texts in printed for pair in texts.items()], installed_fonts)
        if self.drawings.refusal:
            raise Unsupported(self.drawings.refusal, missing)
        return missing

    def read_groups(self):
        """Renvoie les caractères des groupes de dessins, par police. Un second moteur les lit à part.

        Aucun remplacement ne les change.
        """
        docx = grouped_text(self.template.read_bytes())
        if not docx:
            return {}
        with second_engines, tempfile.TemporaryDirectory(dir=self.folder) as folder:
            copy = Path(folder, "groups.docx")
            copy.write_bytes(docx)
            with self.process_lock:
                # Dans le même groupe de processus que le premier, il s'arrêtera avec lui.
                reader = launch(copy, process_group=self.process.pid)
            with reader:
                return read_answer(reader)

    def save(self, extension, with_properties):
        """Enregistre en « docx » ou en « pdf », et renvoie le contenu du fichier.

        Sans `with_properties`, le fichier n'a ni titre, ni auteur, ni sujet, ni mots-clés ; le document les garde.
        Un PDF demande d'abord `check_printing`, sans quoi il pourrait différer de celui de Word.
        """
        output = self.folder / f"output.{extension}"
        self.ask("save", extension, str(output), with_properties)
        content = output.read_bytes()
        # Si le moteur n'écrit rien la prochaine fois, ce fichier ne doit pas passer pour le nouveau.
        output.unlink()
        if extension == "docx" and read_kind(content) == "docx":
            return with_parts(content, put_back(content, self.xml_data))
        if extension == "pdf" and is_sound_pdf(content):
            return content
        raise EngineFailure

    def close(self):
        """Arrête le moteur, même en plein travail, et efface le dossier."""
        with self.process_lock:
            if self.process:
                # Tout le groupe : docbuilder, x2t et le second moteur de `read_groups`.
                with contextlib.suppress(ProcessLookupError):
                    os.killpg(self.process.pid, signal.SIGKILL)
                self.process.wait()
            # L'opération interrompue peut encore écrire un instant dans le dossier.
            while self.folder.exists():
                shutil.rmtree(self.folder, ignore_errors=True)


def open_document(name, template, method="Open", extension=None):
    """Ouvre un document, s'il reste une place. Il l'occupe dès maintenant, car d'autres peuvent s'ouvrir aussi.

    Avec la méthode « Add », c'est un nouveau document, fait d'après ce modèle. `extension` est celle du modèle, si elle
    annonce ce qu'il contient.
    """
    with documents_lock:
        if len(documents) >= MAX_DOCUMENTS:
            raise TooManyDocuments
        documents[name] = document = Document()
    kind = read_kind(template, MAX_UNPACKED_SIZE)
    if not kind:
        raise CorruptedTemplate
    if extension not in (kind, None):
        raise WrongExtension
    if kind in ("docm", "dotm"):
        raise Unsupported("le modèle peut contenir des macros (DOCM ou DOTM)")
    if kind == "dotx":
        if method == "Add":
            check_new_document(template)
        elif not extension:
            # Word l'enregistre en DOTX quand l'application ne dit pas le format. L'adaptateur COM doit donc le savoir.
            raise Unsupported("le modèle est un DOTX sans l'extension .dotx")
        template = as_docx(template)
    document.open(template, method == "Add")


def close(name):
    """Ferme un document, s'il est encore ouvert."""
    if document := documents.pop(name, None):
        document.close()


def index_fonts():
    """Relève les polices du moteur et du site : docbuilder en écrit l'index à la première ouverture."""
    blank = Document()
    # Ce relevé dure 2 s pour 3 000 polices. S'il se bloque, le conteneur s'arrête, et Docker le relance.
    deadline = threading.Timer(60, blank.close)
    deadline.start()
    blank.open(BLANK_TEMPLATE.read_bytes())
    deadline.cancel()
    blank.close()
    # Sinon, il le récrirait dès qu'une police est ajoutée, pendant que d'autres documents le lisent.
    for path in (*FONT_INDEX.iterdir(), FONT_INDEX):
        path.chmod(0o500)
    installed_fonts.update(read_index(FONT_INDEX / "AllFonts.js"))


def log_unexpected_error():
    """Note le type et l'endroit d'une erreur imprévue, sans son message, qui peut citer un document."""
    error = sys.exception()
    frames = traceback.extract_tb(error.__traceback__)
    entry = {
        "time": datetime.datetime.now(datetime.UTC).isoformat(timespec="milliseconds"),
        "error": type(error).__name__,
        "at": [f"{frame.filename}:{frame.lineno}" for frame in frames],
    }
    print(json.dumps(entry), flush=True)


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        """Dit que l'adaptateur moteur est prêt."""
        self.reply(200)

    def do_POST(self):
        content = self.rfile.read(int(self.headers["Content-Length"]))
        path, _, query = self.path.partition("?")
        _, name, action = path.split("/")
        status, answer = 200, b""
        try:
            answer = self.act(name, action, dict(urllib.parse.parse_qsl(query)), content)
        except UnknownDocument:
            status = 404
        except TooLarge:
            status = 413
        except WrongExtension:
            status = 415
        except CorruptedTemplate:
            status = 422
        except Unsupported as error:
            status, answer = 501, json.dumps(error.args).encode()
        except TooManyDocuments:
            status = 503
        except Exception:
            status = 502
            # Un document fermé en plein travail fait échouer l'opération n'importe où : rien d'imprévu.
            if name in documents:
                log_unexpected_error()
        if action == "open" and status != 200:
            close(name)
        try:
            self.reply(status, answer)
        except ConnectionError:
            # Le proxy n'attend plus : pour lui, le document est fermé.
            close(name)

    def do_DELETE(self):
        """Ferme tous les documents : le proxy redémarre, et n'en connaît plus aucun."""
        for name in list(documents):
            close(name)
        self.reply(200)

    def act(self, name, action, arguments, content):
        document = documents.get(name)
        if not document and action != "open":
            raise UnknownDocument
        match action:
            case "open":
                open_document(name, content, **arguments)
            case "replace":
                return json.dumps(document.replace(**json.loads(content))).encode()
            case "home":
                document.go_to_start()
            case "find":
                return json.dumps(document.find(**json.loads(content))).encode()
            case "type":
                document.type(**json.loads(content))
            case "compatibility-mode":
                # Aucun remplacement ne le change.
                return json.dumps(read_compatibility_mode(document.template)).encode()
            case "check-printing":
                return json.dumps(document.check_printing()).encode()
            case "save":
                return document.save(**json.loads(content))
            case "close":
                close(name)
        return b""

    def reply(self, status, content=b""):
        self.send_response(status)
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        # Sans contenu, le proxy a déjà toute la réponse et a pu raccrocher : écrire, même rien, échouerait.
        if content:
            self.wfile.write(content)

    def log_message(self, *arguments):
        """N'écrit rien : la bibliothèque standard citerait le chemin, donc l'identifiant du document."""


class Server(ThreadingMixIn, UnixStreamServer):
    daemon_threads = True
    # Un socket Unix refuse aussitôt les ordres qui débordent de sa file d'attente, au lieu de les faire patienter.
    request_queue_size = 1024

    def handle_error(self, *arguments):
        # Le proxy raccroche quand une réponse tarde trop.
        if not isinstance(sys.exception(), ConnectionError):
            log_unexpected_error()


if __name__ == "__main__":
    SOCKET.unlink(missing_ok=True)
    index_fonts()
    Server(str(SOCKET), Handler).serve_forever()
