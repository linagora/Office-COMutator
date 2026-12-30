"""Tests du service par l'API du proxy, avec le vrai moteur. Ils se lancent avec scripts/test.sh."""

import contextlib
import html
import http.client
import io
import itertools
import json
import os
import re
import secrets
import socket
import ssl
import struct
import subprocess
import sys
import tempfile
import time
import typing
import unittest
import urllib.parse
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from pathlib import Path
from unittest import mock

import check_documents
import check_same
from damaged_docx import as_kind, damaged, damaged_templates, with_zeros
from docx_text import STRICT, TRANSITIONAL, W, paragraph_text, parse, texts, xml_data
from old_doc import damaged_docs, old_doc
from pdf_objects import check_fonts, without_sizes
from sample_pictures import KEPT, LOST
from unsupported_docx import (
    CELL_LABELS,
    CHECK_BOX,
    CORE_PROPERTIES,
    FIELD_PLACES,
    FIELDS,
    OLD_DATE,
    OUTLINE,
    PREFIXES,
    RECALCULATED,
    SHAPE,
    TEXT_BOXES,
    control,
    drawing_paragraph,
    field,
    formula,
    in_font,
    old_picture,
    picture,
    printable_template,
    simple_field,
    symbol,
    text_box,
    text_in,
    unprintable_templates,
    unsupported_templates,
    versions,
    with_body,
    with_bullet,
    with_chart,
    with_compatibility_mode,
    with_every_prefix,
    with_footer,
    with_note,
    with_number,
    with_other_prefix,
    with_part,
    with_picture,
    with_properties,
    with_recent_chart,
    with_settings,
    with_smartart_text,
    with_style,
    with_table,
    with_xml_data,
    wrapped_drawing,
)
from word_layout import LAYOUT, REFUSED_VALUES, VALUES, describe

ROOT = Path(__file__).resolve().parent.parent
VERSION = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
FIXTURES = ROOT / "fixtures"
TEMPLATE = (FIXTURES / "template.docx").read_bytes()
HARD_CASES = (FIXTURES / "template-limites.docx").read_bytes()
PLACES = (FIXTURES / "template-emplacements.docx").read_bytes()
LOOKALIKES = Path(__file__).with_name("word_lookalikes.json")
APPLICATION_ANSWERS = Path(__file__).with_name("application_answers.jsonl").read_text(encoding="utf-8")
# Réponses de Word à tests/application_answers.py : {question: réponse}.
WORD_ANSWERS = {answer.pop("case"): answer for answer in map(json.loads, APPLICATION_ANSWERS.splitlines())}
LINKS = "word/_rels/document.xml.rels"
GROUPED = with_body(TEMPLATE, TEXT_BOXES["groupe"] % f"<w:p>{text_in('Arial')}</w:p>")
# Police d'un texte de graphique ou de SmartArt, puis puce, à compléter.
LATIN, BULLET = '<a:latin typeface="%s"/>', '<a:buFont typeface="Wingdings"/><a:buChar char="%s"/>'

# Les deux façons d'omettre un argument : l'envoyer à `null`, ou ne pas l'envoyer.
ABSENT = ...
OMITTED = (None, ABSENT)

# Suites de gestes refusées en cours de route : nombre de gestes acceptés, puis raison.
REFUSED_SEQUENCES = {
    "{{rue}} | Wrap=1 : {{ville}} | {{ville}}": (1, "la sélection n'est pas au début"),
    "{{rue}} | Selection : {{ville}} | {{ville}}": (1, "la sélection n'est pas au début"),
    "{{ville}} | Content : {{rue}} | {{ville}} | {{ville}} | {{ville}}": (2, "un remplacement"),
    "{{ville}} | Content : {{rue}} | taper : Lyon | {{ville}}": (2, "un remplacement"),
    "taper : Lyon | {{ville}}": (0, "aucun texte trouvé"),
    "{{ville}} | taper : Ly | taper : on | {{ville}}": (2, "aucun texte trouvé"),
    "{{ville}} | taper : Lyon | Selection : {{ville}} | {{ville}}": (2, "la sélection n'est pas au début"),
}
# Nom que le moteur choisi inscrit dans les propriétés de chaque document.
PRODUCER = {"onlyoffice": b">ONLYOFFICE/", "euro-office": b">Euro Office/"}[os.environ["COMUTATOR_ENGINE"]]
TOKEN = os.environ["COMUTATOR_TOKEN"]

# Statut HTTP et code transmis à l'application cliente, d'après la spec.
ERRORS = {
    "invalid-request": (400, "0x80070057"),
    "unauthorized": (401, "0x80070005"),
    "unknown-session": (404, "0x800706BA"),
    "unknown-document": (404, "0x80010108"),
    "unexpected-number": (409, "0x80004005"),
    "incompatible-version": (409, "0x80004005"),
    "document-too-large": (413, "0x8007000E"),
    "corrupted-template": (422, "0x800A1401"),
    "wrong-extension": (422, "0x800A141F"),
    "old-format": (422, "0x800A1898"),
    "value-too-long": (422, "0x800A16DE"),
    "unknown-save-format": (422, "0x800A1200"),
    "unknown-export-format": (422, "0x80070057"),
    "not-a-number": (422, "0x800A141A"),
    "wrong-number-of-copies": (422, "0x800A141C"),
    "no-page": (422, "0x800A1415"),
    "internal-error": (500, "0x80004005"),
    "not-compared": (501, "0x80004001"),
    "engine-failure": (502, "0x80004005"),
    "too-many-documents": (503, "0x8007000E"),
    "operation-timeout": (504, "0x80004005"),
}

# Pour les autres arguments d'un enregistrement, le proxy n'accepte que la valeur par défaut de Word.
SAVE_AS_DEFAULTS = {
    "LockComments": False,
    "Password": "",
    "AddToRecentFiles": True,
    "WritePassword": "",
    "ReadOnlyRecommended": False,
    "EmbedTrueTypeFonts": False,
    "SaveNativePictureFormat": False,
    "SaveFormsData": False,
    "SaveAsAOCELetter": False,
    "Encoding": 0,
    "InsertLineBreaks": False,
    "AllowSubstitutions": False,
    "LineEnding": 0,
    "AddBiDiMarks": False,
    "CompatibilityMode": 0,
}
EXPORT_DEFAULTS = {
    "OpenAfterExport": False,
    "OptimizeFor": 0,
    "Range": 0,
    "From": 1,
    "To": 1,
    "Item": 0,
    "IncludeDocProps": False,
    "KeepIRM": True,
    "CreateBookmarks": 0,
    "DocStructureTags": True,
    "BitmapMissingFonts": True,
    "UseISO19005_1": False,
}
# De même pour `Document.PrintOut`.
PRINT_DEFAULTS = {
    "Background": True,
    "Append": False,
    "Range": 0,
    "OutputFileName": "",
    "From": "",
    "To": "",
    "Item": 7,
    "Copies": 1,
    "Pages": "",
    "PageType": 0,
    "PrintToFile": False,
    "Collate": True,
    "ActivePrinterMacGX": "",
    "ManualDuplexPrint": False,
    "PrintZoomColumn": 0,
    "PrintZoomRow": 0,
    "PrintZoomPaperWidth": 0,
    "PrintZoomPaperHeight": 0,
}


def compose(*arguments, override=None):
    command = ["docker", "compose", *arguments]
    return subprocess.run(command, input=override, capture_output=True, text=True, check=True).stdout


def start_service():
    """Attend que le service soit prêt, avec les réglages actuels."""
    global PROXY
    compose("up", "--wait")
    # Le port change à chaque démarrage du proxy.
    PROXY = compose("port", "proxy", "8080").strip()


def run_in(service, *command):
    """Lance une commande dans un conteneur, pour observer ce que l'API ne montre pas."""
    return compose("exec", "-T", service, *command)


def in_engine(script):
    """Lance un script de sh dans le conteneur du moteur."""
    return run_in("engine", "sh", "-c", script)


def leftovers():
    """Dossiers temporaires et processus du moteur : un de chaque par document ouvert."""
    return in_engine("ls -A /tmp; cat /proc/[0-9]*/comm | grep -E 'docbuilder|x2t' || true").split()


def processes(program):
    """Désigne les processus d'un programme, dans un script de `in_engine`. L'adaptateur moteur est `python3`."""
    # Le contrôle de santé est aussi un python3, mais il n'a pas de parent dans le conteneur.
    return f"$(cat /proc/[0-9]*/stat | awk '$2 ~ /{program}/ && $4 {{print $1}}')"


@contextlib.contextmanager
def suspended(program):
    """Suspend jusqu'à la fin du bloc les processus d'un programme, et donne leurs numéros.

    Les opérations qui en ont besoin durent alors jusque-là.
    """
    numbers = in_engine(f"echo {processes(program)}").strip()
    in_engine(f"kill -STOP {numbers}")
    try:
        yield numbers
    finally:
        # Certains de ces processus ont pu être arrêtés.
        in_engine(f"kill -CONT {numbers} || true")


def suspend_next(program):
    """Suspend les processus d'un programme du moteur dès qu'il en démarre un : l'opération en cours n'en finit plus."""
    script = (
        f'running="{processes(program)}"; until [ "$now" != "$running" ] && kill -STOP $now 2> /dev/null; '
        f'do now="{processes(program)}"; done'
    )
    run_in("engine", "timeout", "10", "sh", "-c", script)


def wait_until(check):
    """Attend qu'une condition soit vraie."""
    deadline = time.monotonic() + 10
    while not check():
        if time.monotonic() > deadline:
            raise AssertionError("condition attendue en vain")
        time.sleep(0.1)


class Refused(Exception):
    """Une erreur rendue par l'API : son statut HTTP et son contenu."""

    def __init__(self, status, error):
        super().__init__(f"{status} {error}")
        self.status = status
        self.error = error


class Printout(typing.NamedTuple):
    """Les pages à imprimer, et ce que l'imprimante doit en faire."""

    pdf: bytes
    settings: dict


TLS = None  # EncryptionTest y met un contexte TLS pour parler au proxy en HTTPS ; None sinon, en clair.


def connect():
    """Une connexion au proxy : en TLS si un test l'a demandé, en clair sinon."""
    if TLS is not None:
        return http.client.HTTPSConnection(PROXY, timeout=20, context=TLS)
    return http.client.HTTPConnection(PROXY, timeout=20)


def call(method, path, content=b"", headers={}, authorization=f"Bearer {TOKEN}", wait=True):
    """Envoie une demande au proxy. `content` part tel quel s'il est brut, en JSON sinon.

    Sans `wait`, la connexion est coupée avant la réponse. Échoue si celle-ci est un PDF dont une police annonce un
    nombre faux de caractères.
    """
    if authorization is not None:
        headers = {**headers, "Authorization": authorization}
    connection = connect()
    try:
        connection.request(method, path, content if isinstance(content, bytes) else json.dumps(content), headers)
        if not wait:
            return None
        response = connection.getresponse()
        answer = response.read()
    finally:
        connection.close()
    match response.getheader("Content-Type"):
        case "application/json":
            answer = json.loads(answer)
        case "application/pdf":
            check_fonts(answer)
    if response.status != 200:
        raise Refused(response.status, answer["error"])
    settings = response.getheader("Print-Settings")
    return Printout(answer, json.loads(settings)) if settings else answer


def read_log(service, skipped=0, minimum=0):
    """Lignes d'opération d'un conteneur, sans les premières. La ligne de démarrage (version) est écartée.

    Docker les recueille avec un léger retard.
    """
    for _ in range(50):
        entries = [json.loads(line) for line in compose("logs", "--no-log-prefix", service).splitlines()]
        entries = [entry for entry in entries if "event" not in entry][skipped:]
        if len(entries) >= minimum:
            break
        time.sleep(0.1)
    return entries


def send_raw(request, end=False):
    """Envoie des octets bruts au proxy. Renvoie le statut, les en-têtes et le contenu de sa réponse.

    Avec `end`, le proxy apprend avant de répondre que rien ne suivra.
    """
    host, port = PROXY.split(":")
    with socket.create_connection((host, int(port)), timeout=20) as connection:
        connection.sendall(request)
        if end:
            connection.shutdown(socket.SHUT_WR)
        response = http.client.HTTPResponse(connection)
        response.begin()
        return response.status, dict(response.getheaders()), response.read()


def with_title(*texts):
    """Met d'autres textes, un par paragraphe, à la place du titre de template.docx."""
    title = "Compte rendu de consultation"
    xml = html.escape(title.join(texts), quote=False).replace(title, "</w:t></w:r></w:p><w:p><w:r><w:t>")
    return damaged(TEMPLATE, "word/document.xml", lambda part: part.replace(title.encode(), xml.encode()))


def with_five_pages():
    """template.docx, suivi de quatre pages, dont la première en paysage. Chacune porte son numéro en grand."""
    with zipfile.ZipFile(io.BytesIO(TEMPLATE)) as archive:
        portrait = re.search(r"<w:sectPr>.*</w:sectPr>", archive.read("word/document.xml").decode())[0]
    landscape = portrait.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906" w:orient="landscape"')
    next_page = "<w:pageBreakBefore/>"
    numbers = (
        f'<w:p><w:pPr>{properties}</w:pPr><w:r><w:rPr><w:sz w:val="144"/></w:rPr><w:t>{number}</w:t></w:r></w:p>'
        for number, properties in enumerate((portrait, landscape, "", next_page, next_page), 1)
    )
    return with_body(TEMPLATE, "".join(numbers))


def count_pages(pdf):
    """Vérifie qu'un PDF est entier et compte ses pages, que les deux moteurs y décrivent en clair."""
    end = re.search(rb"startxref\s+(\d+)\s+%%EOF\s*$", pdf)
    if not (pdf.startswith(b"%PDF-") and end and re.match(rb"\d+ \d+ obj\s", pdf[int(end[1]) :])):
        raise AssertionError("PDF incomplet")
    return len(re.findall(rb"/Type\s*/Page\b", pdf))


def chosen_pages(settings):
    """Donne une à une les pages à imprimer, que `settings` donne par suites : début, fin et pas."""
    return [page for start, end, step in settings["pages"] for page in range(start, end + step // abs(step), step)]


def without_dates(pdf):
    """Un PDF sans ses dates. À cela près, un moteur écrit toujours les mêmes octets pour un même document."""
    return re.sub(rb"D:\d{14}|\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d", b"", pdf)


def font_names(pdf):
    """Noms des polices d'un PDF, que les deux moteurs y écrivent en clair après un préfixe."""
    return {name.decode().replace("#20", " ") for name in re.findall(rb"/BaseFont\s*/[A-Z]{6}\+([^\s/<>]+)", pdf)}


class Session:
    """Une session, telle que l'ouvrira l'adaptateur COM."""

    def __init__(self):
        self.path = f"/v1/sessions/{secrets.token_hex(16)}"
        self.number = 0
        call("PUT", self.path, {"application": "word"})

    def send(self, path, content, wait=True):
        """Envoie une demande avec le numéro suivant."""
        self.number += 1
        self.request = path, content
        return self.repeat(wait=wait)

    def repeat(self, number=None, wait=True):
        """Envoie de nouveau la dernière demande, avec le même numéro si aucun n'est donné."""
        number = self.number if number is None else number
        return call("POST", *self.request, {"Operation-Number": str(number)}, wait=wait)

    def open(self, template=TEMPLATE, **arguments):
        path = f"{self.path}/documents"
        query = f"?{urllib.parse.urlencode(arguments)}" if arguments else ""
        return Document(self, f"{path}/{self.send(f'{path}{query}', template)['document']}")

    @contextlib.contextmanager
    def announce(self, length, token=TOKEN):
        """Envoie les en-têtes d'une ouverture, comme curl et .NET, qui attendent une invitation à envoyer le modèle.

        Donne la connexion et le début de la réponse.
        """
        self.number += 1
        headers = {
            "Authorization": f"Bearer {token}",
            "Operation-Number": str(self.number),
            "Content-Length": str(length),
            "Expect": "100-continue",
        }
        with contextlib.closing(connect()) as connection:
            connection.request("POST", f"{self.path}/documents", headers=headers)
            yield connection, connection.sock.recv(len(b"HTTP/1.1 100 Continue\r\n\r\n"))

    def give_sign_of_life(self):
        return call("POST", f"{self.path}/alive")

    def quit(self, **arguments):
        return self.send(f"{self.path}/quit", {"SaveChanges": 0, **arguments})


class Document:
    """Un document ouvert dans une session."""

    def __init__(self, session, path):
        self.session = session
        self.path = path

    def send(self, operation, content, **options):
        if isinstance(content, dict):
            content = {name: value for name, value in content.items() if value is not ABSENT}
        return self.session.send(f"{self.path}/{operation}", content, **options)

    def replace(self, find, value, wait=True, **arguments):
        compared = {
            "FindText": find,
            "MatchCase": True,
            "MatchWholeWord": False,
            "MatchWildcards": False,
            "MatchSoundsLike": False,
            "MatchAllWordForms": False,
            "Forward": True,
            "Wrap": 0,
            "Format": False,
            "ReplaceWith": value,
            "Replace": 2,
        }
        return self.send("replace", {**compared, **arguments}, wait=wait)

    def home(self, **arguments):
        """Ramène la sélection au début, comme `HomeKey`."""
        return self.send("home", {"Unit": 6, **arguments})

    def find(self, text, wait=True, **arguments):
        """Cherche un texte à partir de la sélection, sans rien remplacer."""
        return self.send("find", {"FindText": text, "MatchCase": True, **arguments}, wait=wait)

    def type(self, text, wait=True):
        """Tape un texte à la place de celui qu'une recherche vient de trouver, comme `TypeText`."""
        return self.send("type", {"Text": text}, wait=wait)

    def save(self, **arguments):
        return self.send("save", {"method": "SaveAs2", "FileFormat": 12, **arguments})

    def export(self, **arguments):
        """Demande un PDF comme l'application cliente, avec les valeurs par défaut que pywin32 ajoute."""
        return self.send("save", {"method": "ExportAsFixedFormat", "ExportFormat": 17, **EXPORT_DEFAULTS, **arguments})

    def print(self, **arguments):
        """Demande les pages à imprimer, en PDF."""
        return self.send("print", arguments)

    def text(self):
        """Texte du document enregistré, un paragraphe par ligne, en-têtes, pieds et notes compris."""
        return "\n".join(line for lines in texts(io.BytesIO(self.save())).values() for line in lines)

    def body(self):
        """Corps du document enregistré, avec « \\r » entre deux paragraphes, même vides, comme `Content.Text`."""
        body = parse(io.BytesIO(self.save()))["word/document.xml"]
        return "\r".join(map(paragraph_text, body.iter(W + "p")))

    def close(self, **arguments):
        return self.send("close", {"SaveChanges": 0, **arguments})


def word_results(start):
    """Réponses de Word aux questions qui commencent ainsi : {suite de la question: réponse}."""
    return {
        case.removeprefix(start): answer["result"] for case, answer in WORD_ANSWERS.items() if case.startswith(start)
    }


def act(document, step):
    """Fait un geste d'une suite de tests/application_answers.py. Renvoie si un texte a été trouvé."""
    answer = {}
    match step.split(" : "):
        case ["début"]:
            answer = document.home()
        case ["enregistrer"]:
            document.save()
        case ["taper", text]:
            document.type(text)
        case ["ne rien taper"]:
            document.type("")
        case ["Content" | "Selection" as start, text]:
            answer = document.replace(text, "Dupont", object=start)
        case ["sans la casse", text]:
            answer = document.find(text, MatchCase=False)
        case ["Wrap=1", text]:
            answer = document.find(text, Wrap=1)
        case [text]:
            answer = document.find(text)
    return answer.get("found")


def fill_by_typing(document, text, value):
    """Tape une valeur à la place de chaque occurrence d'un texte. Renvoie combien ont été trouvées."""
    document.home()
    for count in itertools.count():
        if not document.find(text)["found"]:
            return count
        document.type(value)


class ServiceTest(unittest.TestCase):
    """Outils communs aux tests du service, qui démarre avec les réglages de chaque classe."""

    settings = {}

    @classmethod
    def setUpClass(cls):
        cls.enterClassContext(mock.patch.dict(os.environ, cls.settings))
        start_service()

    def session(self):
        session = Session()
        self.addCleanup(session.quit)
        return session

    @contextlib.contextmanager
    def assertRefused(self, name, mention="."):
        """Vérifie l'erreur rendue et ce que son message mentionne."""
        with self.assertRaises(Refused) as caught:
            yield
        error = caught.exception.error
        self.assertEqual((error["id"], caught.exception.status, error["code"]), (name, *ERRORS[name]))
        self.assertIn(mention, error["message"])
        self.assertNotRegex(error["message"], "{{|Dupont", "le message contient un repère ou une valeur")

    def assertOpenedOnce(self, document, repeated_answer):
        """Vérifie qu'une ouverture renvoyée a redonné le document déjà ouvert, seul dans le moteur."""
        self.assertEqual(repeated_answer["document"], document.path.rpartition("/")[2])
        self.assertEqual(len(leftovers()), 2, "un second document a été ouvert")

    def assertNothingSensitiveInLogs(self, words=("Dupont",)):
        """Ni valeur, ni repère, ni identifiant, ni jeton."""
        self.assertNotRegex(compose("logs"), "|".join([*words, "{{", "[0-9a-f]{32}"]))


class VersionTest(ServiceTest):
    """L'adaptateur COM annonce sa version à l'ouverture ; le service accepte la sienne et le mineur précédent."""

    MAJOR, MINOR, PATCH = (int(part) for part in VERSION.split("."))

    def create(self, version):
        """Ouvre une session en annonçant cette version, ou aucune si elle est None, et renvoie la réponse."""
        path = f"/v1/sessions/{secrets.token_hex(16)}"
        return call("PUT", path, {"application": "word"} | ({"version": version} if version is not None else {}))

    def test_accepts_its_own_version_and_answers_with_it(self):
        self.assertEqual(self.create(VERSION), {"version": VERSION})

    def test_accepts_the_previous_minor_and_ignores_the_patch(self):
        for version in (f"{self.MAJOR}.{self.MINOR}.99", f"{self.MAJOR}.{max(self.MINOR - 1, 0)}.0"):
            with self.subTest(version=version):
                self.assertEqual(self.create(version), {"version": VERSION})

    def test_refuses_a_newer_version_with_both_numbers(self):
        newer = f"{self.MAJOR}.{self.MINOR + 1}.0"
        with self.assertRaises(Refused) as caught:
            self.create(newer)
        error = caught.exception.error
        self.assertEqual((caught.exception.status, error["id"]), (409, "incompatible-version"))
        self.assertIn(VERSION, error["message"])
        self.assertIn(newer, error["message"])
        self.assertIn("mettez à jour le service", error["message"])

    def test_refuses_a_version_more_than_one_minor_away(self):
        for version in (f"{self.MAJOR}.{self.MINOR + 2}.0", f"{self.MAJOR + 1}.0.0"):
            with self.subTest(version=version), self.assertRefused("incompatible-version", version):
                self.create(version)

    def test_refuses_a_malformed_version(self):
        for version in ("0.1", "", "0.1.x", "1"):
            with self.subTest(version=version), self.assertRefused("invalid-request", "version"):
                self.create(version)

    def test_a_client_without_the_adapter_announces_no_version(self):
        """Un programme qui appelle l'API sans passer par l'adaptateur COM n'annonce rien : aucun contrôle."""
        self.assertEqual(self.create(None), {"version": VERSION})

    def test_logs_the_announced_version(self):
        announced = f"{self.MAJOR}.{self.MINOR}.7"
        before = len(read_log("proxy"))
        self.create(announced)
        entries = read_log("proxy", minimum=before + 1)
        created = [one.get("adapter_version") for one in entries if one.get("operation") == "create"]
        self.assertIn(announced, created)


class EncryptionTest(ServiceTest):
    """Le proxy sert en TLS quand un certificat est présent, et refuse de s'ouvrir au réseau sans."""

    TLS_FIXTURE = FIXTURES / "tls"

    def serve_over_tls(self):
        """Redémarre le proxy avec le certificat d'essai au nom de 127.0.0.1, et fait parler les tests en HTTPS."""
        # Les nettoyages jouent à l'envers : cesser le HTTPS, puis oublier le certificat, puis redémarrer en clair.
        self.addCleanup(start_service)
        self.enterContext(mock.patch.dict(os.environ, COMUTATOR_TLS=str(self.TLS_FIXTURE)))
        self.addCleanup(globals().__setitem__, "TLS", None)
        start_service()
        globals()["TLS"] = ssl.create_default_context(cafile=str(self.TLS_FIXTURE / "cert.pem"))

    def test_serves_the_whole_stack_over_tls_with_a_certificate(self):
        self.serve_over_tls()
        self.assertEqual(call("GET", "/v1/health", authorization=None)["ready"], True)
        # Un document ouvert et exporté : la chaîne complète, moteur compris, passe par la liaison chiffrée.
        self.assertTrue(self.session().open().export().startswith(b"%PDF"))

    def test_refuses_a_plain_request_once_it_serves_tls(self):
        self.serve_over_tls()
        clear = http.client.HTTPConnection(PROXY, timeout=20)
        self.addCleanup(clear.close)
        with self.assertRaises((http.client.HTTPException, OSError)):
            clear.request("GET", "/v1/health")
            clear.getresponse()

    def test_refuses_to_open_to_the_network_without_a_certificate(self):
        """Lancé avec une adresse qui n'est pas la machine elle-même et sans certificat, le proxy s'arrête en le disant."""
        with self.assertRaises(subprocess.CalledProcessError) as caught:
            compose("exec", "-T", "-e", "COMUTATOR_ADDRESS=192.0.2.1", "proxy", "python3", "/opt/proxy/proxy.py")
        self.assertIn("certificat", (caught.exception.stderr or "").lower())


class DocumentationTest(unittest.TestCase):
    def test_describes_every_error_argument_and_setting(self):
        names = ("docs/api.md", "docs/install-server.md", "compose.yaml")
        api, server, compose_yaml = ((ROOT / name).read_text() for name in names)
        errors = re.findall(r"^\| `([a-z-]+)` \| (\d+) \| `(\w+)` \|", api, re.MULTILINE)
        self.assertEqual({name: (int(status), code) for name, status, code in errors}, ERRORS)
        saving, _, printing = api.partition("\n### Donner les pages à imprimer\n")
        for section, defaults in ((saving, SAVE_AS_DEFAULTS | EXPORT_DEFAULTS), (printing, PRINT_DEFAULTS)):
            rows = re.findall(r"^\| (`[^|]+`) \| `([^|]+)` \|$", section, re.MULTILINE)
            described = {name: value for names, value in rows for name in re.findall(r"\w+", names)}
            # En JSON, car Python confond 0 et False.
            self.assertEqual(described, {name: json.dumps(value) for name, value in defaults.items()})
        described = re.findall(r"^\| `(COMUTATOR_\w+)` \| (?:aucune|`([^`]+)`)", server, re.MULTILINE)
        self.assertEqual(set(described), set(re.findall(r"\$\{(COMUTATOR_\w+):(?:\?|-([^}]+))", compose_yaml)))


class PackageTest(unittest.TestCase):
    """L'archive du service : les seules sources pour le faire tourner, sans outils de développement ni moteur."""

    def build_archive(self):
        """Fabrique l'archive, l'extrait, et rend le dossier de tête extrait."""
        folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        archive = folder / "service.tar.gz"
        subprocess.run([ROOT / "scripts/package.sh", str(archive)], check=True, capture_output=True)
        extracted = folder / "out"
        extracted.mkdir()
        subprocess.run(["tar", "-xzf", str(archive), "-C", str(extracted)], check=True)
        (root,) = extracted.iterdir()
        return root

    def test_holds_the_service_sources_and_nothing_else(self):
        root = self.build_archive()
        present = {str(path.relative_to(root)) for path in root.rglob("*") if path.is_file()}
        self.assertLessEqual(
            {"compose.yaml", ".dockerignore", ".env.example", "VERSION", "LICENSE", "proxy/proxy.py",
             "proxy/Dockerfile", "engine-adapter/Dockerfile", "engine-adapter/engine_adapter.py",
             "docs/install-server.md"},
            present,
        )
        # Ni outils de développement, ni adaptateur COM, ni moteur (Docker le prend chez son éditeur).
        for forbidden in ("tests", "scripts", "com-adapter", "client", "fixtures", ".github"):
            self.assertEqual([path for path in present if path.split("/")[0] == forbidden], [])
        self.assertNotIn("README.md", present)

    @unittest.skipUnless(
        os.environ.get("COMUTATOR_ENGINE") == "onlyoffice", "l'installation de l'archive s'essaie avec un seul moteur"
    )
    def test_installs_with_todays_command_and_the_service_responds(self):
        root = self.build_archive()
        # Un moteur allégé : l'installation principale tourne encore à côté sur le même runner.
        (root / ".env").write_text(
            f"COMUTATOR_ENGINE=onlyoffice\nCOMUTATOR_TOKEN={TOKEN}\nCOMUTATOR_PORT=0\nCOMUTATOR_ENGINE_MEMORY=2g\n"
        )
        project = "office-comutator-archive"

        def compose_archive(*arguments):
            command = ["docker", "compose", "-p", project, *arguments]
            return subprocess.run(command, cwd=root, capture_output=True, text=True, check=True).stdout

        self.addCleanup(lambda: subprocess.run(["docker", "compose", "-p", project, "down", "--volumes"], cwd=root))
        compose_archive("up", "--build", "--wait")
        port = compose_archive("port", "proxy", "8080").strip().rpartition(":")[2]
        health = http.client.HTTPConnection("127.0.0.1", int(port), timeout=20)
        self.addCleanup(health.close)
        health.request("GET", "/v1/health")
        response = health.getresponse()
        self.assertEqual(response.status, 200)
        self.assertEqual(json.loads(response.read())["ready"], True)


class TemplatesTest(unittest.TestCase):
    """scripts/try-templates.sh, qui démarre sa propre installation du service."""

    maxDiff = None

    def test_tells_what_the_service_makes_of_each_template_of_a_folder(self):
        hidden_text = "<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>masqué</w:t></w:r></w:p>"
        # Un texte de 256 caractères, et un repère à cheval sur le bord d'un lien.
        refused_texts = (
            f"<w:p><w:r><w:t>[{'consigne ' * 28}xx]</w:t></w:r></w:p>"
            '<w:p><w:hyperlink w:anchor="a"><w:r><w:t>{{no</w:t></w:r></w:hyperlink><w:r><w:t>m}}</w:t></w:r></w:p>'
        )
        files = {
            # Word range un fichier ZIP dans ses `.doc`, pour décrire le thème. Il n'en fait pas des DOCX.
            "autres/ancien.doc": old_doc("Bonjour {{nom}}\r", tables={92: TEMPLATE}),
            "autres/lettre.dotx": as_kind(TEMPLATE, "dotx"),
            "autres/ligne masquée.docx": unsupported_templates(TEMPLATE)["une ligne de tableau masquée"],
            "autres/macros.dotm": as_kind(TEMPLATE, "dotm"),
            "autres/photo.DOCX": b"\x89PNG\r\n\x1a\n",
            "autres/repères refusés.docx": with_body(TEMPLATE, refused_texts),
            "autres/sans repère.docx": damaged(
                TEMPLATE, "word/document.xml", lambda part: re.sub(rb"{{\w+}}", b"", part)
            ),
            "autres/sans texte.docx": damaged(
                TEMPLATE, "word/document.xml", lambda part: re.sub(rb"<w:t[ >].*?</w:t>", b"", part)
            ),
            "autres/strict.docx": damaged(
                TEMPLATE, "word/document.xml", lambda part: part.replace(TRANSITIONAL, STRICT)
            ),
            "autres/texte masqué.docx": with_body(TEMPLATE, hidden_text),
            "modèle.docx": TEMPLATE,
            "notes.txt": b"",
            "~$modèle.docx": b"",
            "._modèle.docx": b"",
        }
        with tempfile.TemporaryDirectory() as parent:
            folder = Path(parent, "modèles")
            for name, content in files.items():
                (folder / name).parent.mkdir(parents=True, exist_ok=True)
                (folder / name).write_bytes(content)
            (folder / "autres/absent.docx").symlink_to("nulle part")
            (folder / "privé").mkdir(mode=0)
            dates = {path: path.lstat().st_mtime_ns for path in folder.rglob("*")}
            engine = os.environ["COMUTATOR_ENGINE"]
            command = [ROOT / "scripts/try-templates.sh", engine, folder.name]
            report = subprocess.run(command, cwd=parent, stdout=subprocess.PIPE, text=True, check=True).stdout
            self.assertEqual({path: path.lstat().st_mtime_ns for path in folder.rglob("*")}, dates)
            self.assertEqual({name: (folder / name).read_bytes() for name in files}, files)
        project = f"label=com.docker.compose.project=office-comutator-templates-{engine}"
        containers = subprocess.run(["docker", "ps", "--all", "--quiet", "--filter", project], capture_output=True)
        self.assertEqual(containers.stdout, b"")
        self.assertEqual(
            report,
            """\
aucun document  autres/absent.docx : fichier illisible, No such file or directory
DOCX et PDF     autres/ancien.doc (textes remplacés : 1 sur 1)
DOCX et PDF     autres/lettre.dotx (textes remplacés : 3 sur 3)
aucun document  autres/ligne masquée.docx : le modèle contient une ligne de tableau masquée
aucun document  autres/macros.dotm : le modèle peut contenir des macros (DOCM ou DOTM)
aucun document  autres/photo.DOCX : Le modèle est corrompu, ou n'est ni un DOCX, ni un DOTX, ni un .doc
DOCX et PDF     autres/repères refusés.docx (textes remplacés : 2 sur 4) : « [consigne consigne consigne consigne \
consign… », le texte dépasse 255 caractères, ou contient un signe jamais comparé à Word ; « {{nom}} », un repère \
chevauche le bord d'un lien ou d'un contrôle de contenu
DOCX et PDF     autres/sans repère.docx (textes remplacés : 1 sur 1)
DOCX et PDF     autres/sans texte.docx (aucun texte à remplacer)
DOCX et PDF     autres/strict.docx (textes remplacés : 3 sur 3)
DOCX seulement  autres/texte masqué.docx (textes remplacés : 3 sur 3) : PDF d'un modèle qui contient un texte masqué
DOCX et PDF     modèle.docx (textes remplacés : 3 sur 3)

Modèles :
   7  DOCX et PDF
   1  DOCX seulement
   4  aucun document

Modèles par cause de refus :
   1  Le modèle est corrompu, ou n'est ni un DOCX, ni un DOTX, ni un .doc
   1  PDF d'un modèle qui contient un texte masqué
   1  fichier illisible, No such file or directory
   1  le modèle contient une ligne de tableau masquée
   1  le modèle peut contenir des macros (DOCM ou DOTM)
   1  le texte dépasse 255 caractères, ou contient un signe jamais comparé à Word
   1  un repère chevauche le bord d'un lien ou d'un contrôle de contenu

Textes remplacés : 16 sur 18
Autres fichiers, ignorés : 3
Dossier illisible, ignoré : privé
""",
        )


class ApiTest(ServiceTest):
    def test_the_example_of_the_documentation_fills_the_template_for_each_patient(self):
        command = re.search(r"^```bash\n(.+?)^```", (ROOT / "docs/api.md").read_text(), re.MULTILINE | re.DOTALL)[1]
        with tempfile.TemporaryDirectory() as folder:
            for name in ("docs", "fixtures"):
                Path(folder, name).symlink_to(ROOT / name)
            settings = f"COMUTATOR_TOKEN={TOKEN}\nCOMUTATOR_PORT={PROXY.rpartition(':')[2]}\n"
            Path(folder, ".env").write_text(settings)
            subprocess.run(["bash", "-c", command], cwd=folder, check=True)
            output = Path(folder, "artifacts/exemple")
            for docx in output.glob("*.docx"):
                with zipfile.ZipFile(docx) as archive:
                    self.assertIn(PRODUCER, archive.read("docProps/app.xml"))
                pdf = docx.with_suffix(".pdf").read_bytes()
                check_fonts(pdf)
                self.assertEqual(count_pages(pdf), 1)
            # Le texte d'un PDF ne se lit qu'avec un outil de macOS.
            check_documents.main(output, with_pdf=sys.platform == "darwin")

    def test_counts_occurrences_and_accepts_a_missing_placeholder(self):
        document = self.session().open()
        self.assertEqual(document.replace("{{nom}}", "Dupont"), {"found": True, "count": 3})
        self.assertEqual(document.replace("{{absent}}", "x"), {"found": False, "count": 0})
        self.assertEqual(document.text().count("Dupont"), 3)

    def test_tells_whether_a_text_exists_and_changes_nothing(self):
        document = self.session().open()
        before = document.text()
        self.assertEqual(document.home(), {})
        self.assertEqual(document.find("{{nom}}"), {"found": True})
        self.assertEqual(document.home(), {})
        self.assertEqual(document.find("{{absent}}"), {"found": False})
        self.assertEqual(document.text(), before)

    def test_searches_and_types_from_the_selection_like_word(self):
        """Suites de gestes de tests/application_answers.py, dans le même titre, dont Word a donné le texte à la fin."""
        session, title = self.session(), WORD_ANSWERS["suite dans le titre"]["result"].rstrip("\r")
        sequences = {
            case.partition(" : ")[2]: answer
            for case, answer in WORD_ANSWERS.items()
            if case.startswith(("suite : ", "saisies : "))
        }
        self.assertLess(REFUSED_SEQUENCES.keys(), sequences.keys())
        for sequence, answer in sequences.items():
            with self.subTest(sequence):
                document, steps = session.open(with_title(title)), sequence.split(" | ")
                accepted, reason = REFUSED_SEQUENCES.get(sequence, (len(steps), None))
                self.assertEqual([act(document, step) for step in steps[:accepted]], answer["result"][:accepted])
                if reason:
                    before = document.body()
                    with self.assertRefused("not-compared", reason):
                        act(document, steps[accepted])
                    self.assertEqual(document.body(), before)
                    document.home()
                    self.assertEqual(document.find("{{ville}}"), {"found": True})
                elif "taper" in sequence:
                    self.assertEqual(document.body().partition("\rClinique")[0], answer["seen"][2])
                document.close()

    def test_finds_a_placeholder_as_often_as_word(self):
        session = self.session()
        for name, template in {"template-emplacements.docx": PLACES, "template-limites.docx": HARD_CASES}.items():
            document = session.open(template)
            before = document.text()
            for text, count in word_results(f"trouvés dans {name} : ").items():
                with self.subTest(text, template=name):
                    document.home()
                    if REFUSED_VALUES.get(text.strip("{}")) == {*VALUES}:
                        with self.assertRefused("not-compared"):
                            document.find(text)
                    else:
                        found = [document.find(text)["found"] for _ in range(count + 1)]
                        self.assertEqual(found, [True] * count + [False])
            self.assertEqual(document.text(), before)

    def test_each_document_has_its_own_selection_like_word(self):
        session = self.session()
        first, second = session.open(), session.open()
        order = first, second, first, second, second, second, first, first
        found = [document.find("{{nom}}")["found"] for document in order]
        self.assertEqual(found, WORD_ANSWERS["suite dans deux documents"]["result"])

    def test_refuses_any_other_search_or_move(self):
        document = self.session().open()
        document.find("{{nom}}")
        for argument, value in (
            *((name, True) for name in ("MatchWholeWord", "MatchWildcards", "MatchSoundsLike", "MatchAllWordForms")),
            ("Forward", False),
            ("Wrap", 2),
            ("Format", True),
            ("FindText", ""),
            ("FindText", "^p"),
            # Un remplacement a sa propre opération.
            ("ReplaceWith", "Dupont"),
            ("Replace", 2),
        ):
            with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                document.send("find", {"FindText": "{{nom}}", "MatchCase": True, argument: value})
        with self.assertRefused("not-compared", "MatchCase"):
            document.find("nom", MatchCase=False)
        for argument, value in (("Unit", None), ("Unit", 5), ("Unit", True), ("Extend", 1)):
            with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                document.home(**{argument: value})
        # Un refus ne déplace pas la sélection.
        self.assertEqual([document.find("{{nom}}")["found"] for _ in range(3)], [True, True, False])

    def test_fills_a_template_by_typing_in_place_of_each_placeholder(self):
        """Comme une application qui remplit par la sélection. Une valeur qui contient le repère ne la retient pas."""
        document = self.session().open()
        for placeholder, value in {"{{nom}}": "<{{nom}}>", "{{prenom}}": "Marie"}.items():
            self.assertEqual(fill_by_typing(document, placeholder, value), 3)
        self.assertIn("Nous avons reçu Marie <{{nom}}> en consultation.", document.text())
        document.home()
        document.find("{{telephone}}")
        self.assertEqual(document.type("01 02 03 04 05"), {})

    def test_replacements_apply_in_order(self):
        document = self.session().open()
        self.assertEqual(document.replace("{{nom}}", "{{prenom}}")["count"], 3)
        self.assertEqual(document.replace("{{prenom}}", "Marie")["count"], 6)
        self.assertIn("Nous avons reçu Marie Marie en consultation.", document.text())

    def test_empty_value_removes_the_placeholder(self):
        document = self.session().open()
        document.replace("{{nom}}", "")
        self.assertIn("Nous avons reçu {{prenom}}  en consultation.", document.text())
        self.assertNotIn("{{nom}}", document.text())

    def test_values_are_inserted_exactly_and_never_interpreted(self):
        for value in (
            'É"\'\\ <b>&amp; $& \U0001f600 "}]; Api.Inexistant(); //\nbuilder.CloseFile();',
            "D'Angelo  a dit : « l'été »",
            "{{nom}} $1 \\1 {{prenom}}",
            "tabulation\tpuis saut de ligne de Word\v.",
        ):
            with self.subTest(value):
                document = self.session().open()
                self.assertEqual(document.replace("{{nom}}", value)["count"], 3)
                self.assertEqual(fill_by_typing(document, "{{telephone}}", value), 3)
                self.assertEqual(document.text().count(value), 6)

    def test_refuses_to_type_more_text_than_word_writes(self):
        """Au-delà de 32 767 caractères, Word n'écrit rien, sans le dire. Un emoji compte ici pour deux."""
        document = self.session().open()
        document.find("{{nom}}")
        for value in "a" * 32768, "\U0001f600" * 16384:
            with self.subTest(value[0]), self.assertRefused("not-compared", "32 767"):
                document.type(value)
        document.type("a" * 32767)
        self.assertEqual(document.text().count("a" * 32767), 1)

    def test_refuses_to_type_anything_but_a_text(self):
        document = self.session().open()
        document.find("{{nom}}")
        for value in None, 12, True, ["Dupont"], "\0", "\a", "\f", "\x1f", "\ud800":
            with self.subTest(value), self.assertRefused("not-compared", "Text"):
                document.type(value)
        with self.assertRefused("not-compared", "Texte"):
            document.send("type", {"Text": "Dupont", "Texte": "Dupont"})
        # Un refus ne change ni le document, ni la sélection.
        document.type("Dupont")
        self.assertEqual(document.body().count("Dupont"), 1)
        self.assertEqual(document.body().count("{{nom}}"), 2)

    def assertEveryPlaceLikeWord(self, value, fill, refused_values):
        """Compare le contenu de chaque emplacement à celui relevé dans Word pour cette valeur.

        `fill` la met à la place de chaque occurrence d'un texte, et les compte.
        """
        untouched, expected = describe(io.BytesIO(PLACES)), {}
        references = [json.loads(line) for line in LAYOUT.read_text(encoding="utf-8").splitlines()]
        self.assertEqual(len(references), len(VALUES) * len(untouched))
        document = self.session().open(PLACES)
        for reference in references:
            if reference["value"] != value:
                continue
            place = reference["place"]
            with self.subTest(place, value=value):
                if value in refused_values.get(place, ()):
                    expected[place] = untouched[place]
                    with self.assertRefused("not-compared"):
                        fill(document, "{{%s}}" % place)
                else:
                    expected[place] = reference["content"]
                    self.assertEqual(fill(document, "{{%s}}" % place) > 0, reference["found"])
        for place, content in describe(io.BytesIO(document.save())).items():
            with self.subTest(place, value=value):
                self.assertEqual(content, expected[place])

    def test_fills_every_place_like_word(self):
        for value in VALUES:
            self.assertEveryPlaceLikeWord(
                value, lambda document, text: document.replace(text, value)["count"], REFUSED_VALUES
            )

    def test_types_at_every_place_like_word(self):
        """Word y tape une valeur comme il la remplace, sauf dans un texte écrit de droite à gauche."""
        refused_values = REFUSED_VALUES | {"droite_a_gauche": {*VALUES}}
        for value in "Dupont", "un^pdeux", "^p", "un^p^pdeux":
            typed = value.replace("^p", "\n")
            self.assertTrue(WORD_ANSWERS[f"taper {typed!r}, autres emplacements : même document"]["result"])
            self.assertEveryPlaceLikeWord(
                value, lambda document, text: fill_by_typing(document, text, typed), refused_values
            )

    def test_refuses_to_type_where_word_would_lose_a_setting(self):
        """Word garde ces réglages quand il remplace un repère, et les retire du texte tapé à sa place."""
        lost = WORD_ANSWERS["taper 'Dupont', mises en forme : autres documents"]["result"]
        # Les moteurs perdent fitText, même sans rien écrire. Le test suivant porte sur webHidden.
        seen = [setting for setting in lost if not re.search("fitText|webHidden", setting)]
        self.assertEqual(len(seen), len(lost) - 2)
        runs = "".join(
            f"<w:p><w:r><w:rPr>{setting}</w:rPr><w:t>{{{{{number}}}}}</w:t></w:r></w:p>"
            for number, setting in enumerate(seen)
        )
        document = self.session().open(with_body(TEMPLATE, runs))
        for number, setting in enumerate(seen):
            with self.subTest(setting):
                document.home()
                self.assertTrue(document.find(f"{{{{{number}}}}}")["found"])
                with self.assertRefused("not-compared", "un réglage"):
                    document.type("Dupont")
                self.assertEqual(document.replace(f"{{{{{number}}}}}", "Dupont")["count"], 1)

    def test_refuses_to_find_a_text_hidden_in_the_web_layout(self):
        """Word ne l'y trouve pas avec la sélection, et le moteur ne connaît pas ce réglage."""
        hidden = "<w:r><w:rPr><w:webHidden/></w:rPr><w:t>%s</w:t></w:r>"
        # Word masque ainsi les numéros de page d'une table des matières.
        contents = f"<w:p><w:r><w:t>{{{{ville}}}}</w:t></w:r>{hidden % 12}</w:p>"
        partly = f"<w:p><w:r><w:t>{{{{nom</w:t></w:r>{hidden % '}}'}</w:p>"
        document = self.session().open(with_body(TEMPLATE, contents + partly))
        self.assertTrue(document.find("{{ville}}")["found"])
        document.home()
        with self.assertRefused("not-compared", "affichage Web"):
            document.find("{{nom}}")
        with self.assertRefused("not-compared", "affichage Web"):
            document.replace("{{nom}}", "Dupont", object="Selection")
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 4)
        styled = self.session().open(with_style(TEMPLATE, "character", "Web", "<w:rPr><w:webHidden/></w:rPr>"))
        with self.assertRefused("not-compared", "affichage Web"):
            styled.find("{{nom}}")

    def test_types_after_a_value_of_several_paragraphs(self):
        """Dès qu'un paragraphe est ajouté, le moteur ne donne plus les occurrences dans l'ordre du texte."""
        typed, replaced = self.session().open(), self.session().open()
        for placeholder, value in {"{{prenom}}": "Anne\nMarie", "{{nom}}": "Dupont"}.items():
            self.assertEqual(fill_by_typing(typed, placeholder, value), 3)
            replaced.replace(placeholder, value.replace("\n", "^p"))
        self.assertEqual(typed.body(), replaced.body())
        self.assertIn("Nous avons reçu Anne\rMarie Dupont en consultation.", typed.body())

    def test_types_in_place_of_every_kind_of_space(self):
        """Word trouve aussi ces espaces quand il cherche une espace simple."""
        document = self.session().open(with_title("{{une\u2005ville}} {{une ville}} {{une\u00a0ville}}"))
        self.assertEqual(fill_by_typing(document, "{{une ville}}", "Lyon"), 3)
        self.assertEqual(document.body().partition("\r")[0], "Lyon Lyon Lyon")

    def test_refuses_to_find_a_text_that_overlaps_another(self):
        """Le moteur ne sait pas désigner le second « [[ » de « [[[ »."""
        document = self.session().open(with_title("[[["))
        document.find("[")
        document.type("[")
        with self.assertRefused("not-compared", "chevauche"):
            document.find("[[")

    def test_gives_back_what_it_does_not_replace(self):
        document = self.session().open(PLACES)
        self.assertEqual(describe(io.BytesIO(document.save())), describe(io.BytesIO(PLACES)))

    def test_gives_back_the_xml_data_of_the_template(self):
        """SharePoint et des macros en ajoutent aux modèles. Les moteurs en perdraient une partie sans le dire."""
        accented_name = "<fiche><avant/><Thème>Santé</Thème><après/></fiche>"
        without_elements = "<?mso-contentType?><fiche><!-- note --><![CDATA[a < b]]>&gt;</fiche>"
        template = with_xml_data(TEMPLATE, {3: accented_name, 1: without_elements, 2: "<fiche/>"})
        expected = xml_data(io.BytesIO(template))
        document = self.session().open(template)
        for placeholder in "{{nom}}", "{{prenom}}":
            self.assertEqual(document.replace(placeholder, "Dupont")["count"], 3)
            self.assertEqual(xml_data(io.BytesIO(document.save())), expected)

        # La fiche peut manquer. Le format DOCX veut que son identifiant soit en majuscules et entre accolades.
        for missing in "customXml/_rels/item1.xml.rels", "customXml/itemProps1.xml":
            with self.subTest(missing):
                document = self.session().open(damaged(template, missing))
                contents, properties = zip(*xml_data(io.BytesIO(document.save())))
                self.assertEqual(contents, tuple(content for content, _ in expected))
                for sheet in properties:
                    self.assertRegex(sheet, rb'ds:itemID="\{[0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12}\}"')

    def test_renders_a_template_that_lost_its_xml_data(self):
        template = damaged(with_xml_data(TEMPLATE, {1: "<fiche/>"}), "customXml/item1.xml")
        self.assertEqual(count_pages(self.session().open(template).export()), 1)

    def test_fills_a_paragraph_whose_link_contains_a_bookmark(self):
        """D'un tel lien, le moteur donne le texte, mais rien à la place du signet."""
        bookmark = '<w:bookmarkStart w:id="7" w:name="a"/><w:r><w:t>lien</w:t></w:r><w:bookmarkEnd w:id="7"/>'
        paragraph = f'<w:p><w:r><w:t>{{{{nom}}}}</w:t></w:r><w:hyperlink w:anchor="a">{bookmark}</w:hyperlink></w:p>'
        end = b"<w:sectPr"
        template = damaged(TEMPLATE, "word/document.xml", lambda part: part.replace(end, paragraph.encode() + end))
        document = self.session().open(template)
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 4)
        self.assertTrue(document.body().endswith("Dupontlien"))

    def test_keeps_the_code_of_every_field(self):
        """Word met une erreur, à la mise à jour, dans un champ dont le moteur a changé le code."""
        codes = (
            "AUTHOR",
            "TITLE \\* MERGEFORMAT",
            'IF 1 < 2 "oui & non" ""',
            "= 1 + 2",
            "PAGE \\* roman",
            'HYPERLINK "http://exemple.invalid/a?b=c" \\o "aide"',
            "FORMCHECKBOX",
        )
        content = "".join(f"<w:p>{kind(html.escape(code))}</w:p>" for code in codes for kind in (field, simple_field))
        for place in with_body, with_footer:
            with self.subTest(place.__name__):
                parts = parse(io.BytesIO(self.session().open(place(TEMPLATE, content)).save())).values()
                saved = [code.text for part in parts for code in part.iter(W + "instrText")]
                self.assertEqual(saved, [code for code in codes for _ in range(2)])

    def test_keeps_the_namespaces_that_a_simple_field_declares(self):
        """Son contenu s'en sert encore quand il devient un champ composé. Le PDF demande de relire ce modèle récrit."""
        run = '<w:r><w:rPr><w14:ligatures w14:val="standard"/></w:rPr><w:t>Ancien nom</w:t></w:r>'
        namespace = ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
        content = simple_field("AUTHOR", namespace, run + simple_field("TITLE", result=run))
        document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
        self.assertTrue(document.body().endswith("Ancien nomAncien nom"))
        self.assertEqual(count_pages(document.export()), 1)

    def test_sees_a_formula_in_a_simple_field(self):
        """Après une formule, ONLYOFFICE écrirait la valeur quelques caractères à côté."""
        content = simple_field("AUTHOR", result=formula()) + text_in("Arial", "_{{ville}}")
        document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
        with self.assertRefused("not-compared", "une formule"):
            document.replace("{{ville}}", "Lyon")
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 3)

    def test_types_even_if_the_placeholder_is_also_in_a_formula(self):
        """Word ne trouve pas celui de la formule, et une saisie ne touche pas au paragraphe de cette formule."""
        lines = f"<w:p>{formula('<m:t>{{ville}}</m:t>')}</w:p><w:p>{text_in('Arial', '{{ville}}')}</w:p>"
        document = self.session().open(with_body(TEMPLATE, lines))
        with self.assertRefused("not-compared", "une formule"):
            document.replace("{{ville}}", "Lyon")
        self.assertEqual(fill_by_typing(document, "{{ville}}", "Lyon"), 1)
        self.assertTrue(document.body().endswith("Lyon"))

    def test_fills_a_control_that_contains_a_simple_field(self):
        """Euro-Office ne sait pas décrire un tel contrôle de contenu, donc dire si c'est une liste déroulante."""
        line = f"<w:p>{simple_field('AUTHOR')}{text_in('Arial', '_{{ville}}')}</w:p>"
        document = self.session().open(with_body(TEMPLATE, control(line)))
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 4)
        self.assertEqual(document.replace("{{ville}}", "Lyon")["count"], 1)
        self.assertTrue(document.body().endswith("Dupont_Lyon"))

    def test_refuses_a_placeholder_that_a_field_keeps_the_engine_from_describing(self):
        """Word remplace ces repères. Le moteur ne sait dire ni leurs révisions, ni la sorte du contrôle de contenu."""
        city, country = text_in("Arial", "{{ville}}"), text_in("Arial", "_{{pays}}")
        for reason, content in (
            ("un repère suit immédiatement un champ", field("AUTHOR") + city),
            ("un repère suit immédiatement un champ", simple_field("AUTHOR") + city),
            ("un contrôle de contenu qui contient aussi un champ", control(city + field("AUTHOR"))),
        ):
            with self.subTest(content):
                document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}{country}</w:p>"))
                with self.assertRefused("not-compared", reason):
                    document.replace("{{ville}}", "Lyon")
                self.assertEqual(document.replace("{{pays}}", "France")["count"], 1)
                self.assertIn("{{ville}}", document.body())

    def test_reads_the_codes_of_a_value_like_word(self):
        """Textes relevés dans Word : docs/compatibility-matrix.md."""
        texts = {
            "^pb": "\rb",
            "a^p": "a\r",
            "a\rb": "a\rb",
            "a\r\nb": "a\r\nb",
            "a^^b": "a^b",
            "a\nb": "a\nb",
            "a\tb": "a\tb",
            "a\vb": "a\vb",
        }
        document = self.session().open(with_title(*(f"<{{{{{number}}}}}>" for number in range(len(texts)))))
        for number, value in enumerate(texts):
            self.assertEqual(document.replace(f"{{{{{number}}}}}", value)["count"], 1)
        self.assertEqual(document.body().partition("\rClinique")[0], "\r".join(f"<{text}>" for text in texts.values()))

    def test_ignores_the_case_of_a_placeholder_like_word(self):
        document = self.session().open(with_title("{{Nom}} {{nom}} {{NOM}} {{Nom}}"))
        self.assertEqual(document.replace("{{nOM}}", "d'Hondt Éa", MatchCase=False)["count"], 7)
        self.assertEqual(document.body().partition("\r")[0], "d'Hondt Éa d'Hondt Éa d'Hondt Éa d'Hondt Éa")

    def test_finds_the_same_characters_as_word(self):
        """Autres caractères que Word trouve quand il en cherche un : tests/word_lookalikes.json."""
        session = self.session()
        for match_case, lookalikes in zip((True, False), json.loads(LOOKALIKES.read_text(encoding="utf-8")).values()):
            # Le proxy refuse les guillemets droits dans les deux cas, et ces deux lettres quand la casse est ignorée.
            found = {searched: found for searched, found in lookalikes.items() if searched not in '"İſ'}
            paragraphs = ["".join(found[one][number % len(found[one])] for one in found) for number in range(3)]
            document = session.open(with_title(*(f"{{{paragraph}}}" for paragraph in paragraphs)))
            with self.subTest(match_case=match_case):
                self.assertEqual(document.replace(f"{{{''.join(found)}}}", "", MatchCase=match_case)["count"], 3)

    def test_tells_similar_characters_apart_like_word(self):
        document = self.session().open(
            with_title("{l’âge-été usuel}", "{l´âge-été usuel}", "{l'âge–été usuel}", "{l'âge-ete usuel}")
        )
        self.assertEqual(document.replace("{l'âge-été usuel}", "Dupont")["count"], 1)
        self.assertEqual(document.replace("{l’âge–été usuel}", "Dupont")["count"], 0)

    def test_an_omitted_argument_has_the_same_effect_as_in_word(self):
        """Textes relevés dans Word par tests/probe_word.py."""
        session = self.session()
        for argument, text, find, expected in (
            ("MatchCase", "{{nom}} {{Nom}} {{NOM}}", "{{nom}}", "X X X"),
            ("MatchWholeWord", "nom prenom", "nom", "X preX"),
            ("MatchWildcards", "n?m nam", "n?m", "X nam"),
            ("MatchSoundsLike", "there their", "there", "X their"),
            ("MatchAllWordForms", "go went", "go", "X went"),
            ("Forward", "nom nom", "nom", "X X"),
            ("Wrap", "nom nom", "nom", "X X"),
            ("Format", "nom nom", "nom", "X X"),
            ("ReplaceWith", "nom nom", "nom", " "),
        ):
            for omitted in OMITTED:
                with self.subTest(argument, omitted=omitted):
                    document = session.open(with_title(text))
                    document.replace(find, "X", **{argument: omitted})
                    self.assertEqual(document.body().partition("\r")[0], expected)
                    document.close()
        document = session.open(with_title("{{nom}} {{Nom}} {{NOM}}"))
        document.send("replace", {"FindText": "{{nom}}", "ReplaceWith": "dupont", "Replace": 2})
        self.assertEqual(document.body().partition("\r")[0], "dupont dupont dupont")

    def test_continuing_the_search_and_the_default_format_change_nothing(self):
        """Dans Word non plus, comme le montre tests/probe_objects.py."""
        contents = []
        for wrap, file_format in ((0, 12), (1, 12), (0, 16)):
            document = self.session().open(HARD_CASES)
            self.assertTrue(document.replace("{{nom}}", "Dupont", Wrap=wrap)["found"])
            contents.append(check_same.content(io.BytesIO(document.save(FileFormat=file_format))))
        self.assertEqual(contents[1:], contents[:1] * 2)

    def test_accepts_null_for_an_argument_whose_values_are_all_refused(self):
        document = self.session().open()
        options = dict.fromkeys(("MatchKashida", "MatchDiacritics", "MatchAlefHamza", "MatchControl"))
        self.assertEqual(document.replace("{{nom}}", "Dupont", **options)["count"], 3)
        document.save(FileName=None)
        document.export(OutputFileName=None, FixedFormatExtClassPtr=None)

    def test_refuses_a_placeholder_with_an_invisible_character(self):
        """Word remplace certains de ces repères, mais pas tous."""
        session = self.session()
        for text in (
            "{{n\u200bom}}",
            "{{no\ufeffm}}",
            "{{no\u200em}}",
            "\u200b{{nom}}",
            "{{nom}}\u200d",
            "{{nom}}\u0301",
        ):
            with self.subTest(ascii(text)):
                document = session.open(with_title(text))
                with self.assertRefused("not-compared", "invisible"):
                    document.replace("{{nom}}", "Dupont")
                self.assertEqual(document.replace("{{prenom}}", "Marie")["count"], 3)

    def test_refuses_a_value_of_more_than_255_characters_like_word(self):
        """Word mesure la valeur avant de l'interpréter, et compte un emoji pour deux caractères."""
        document = self.session().open()
        for placeholder, text, longest in (
            ("{{nom}}", "x", 255),
            ("{{prenom}}", "\U0001f600", 127),
            ("{{telephone}}", "^p", 127),
        ):
            with self.subTest(text):
                with self.assertRefused("value-too-long"):
                    document.replace(placeholder, text * (longest + 1))
                self.assertEqual(document.replace(placeholder, text * longest)["count"], 3)

    def test_keeps_filling_the_document_after_saving_it(self):
        document = self.session().open()
        document.replace("{{prenom}}", "Marie")
        self.assertIn("Nous avons reçu Marie {{nom}} en consultation.", document.text())
        for pdf in (document.export(), document.save(FileFormat=17)):
            self.assertEqual(count_pages(pdf), 1)
        document.replace("{{nom}}", "Dupont")
        self.assertIn("Nous avons reçu Marie Dupont en consultation.", document.text())

    def test_replaces_in_the_body_only_like_word(self):
        document = self.session().open(HARD_CASES)
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 6)
        self.assertEqual(
            {line for line in document.text().split("\n") if line.startswith("CAS-")},
            {
                "CAS-SIMPLE Dupont",
                "CAS-RUNS Dupont",
                "CAS-TABLEAU-IMBRIQUE Dupont",
                "CAS-CONTROLE Dupont",
                "CAS-REVISION Dupont",
                "CAS-SUPPRESSION Dupont fin",
                "CAS-COUPE {{nom}}",
                "CAS-CASSE {{NOM}}",
                "CAS-ZONE-TEXTE {{nom}}",
                "CAS-NOTE {{nom}}",
                "CAS-ENTETE {{nom}}",
                "CAS-PIED {{nom}}",
            },
        )

    def test_keeps_the_engine_running_between_replacements(self):
        document = self.session().open()
        for number in range(10):
            started = time.monotonic()
            document.replace("{{nom}}", f"{number} {{{{nom}}}}")
            self.assertLess(time.monotonic() - started, 0.2)
        self.assertIn("{{prenom}} 0 1 2 3 4 5 6 7 8 9 {{nom}}", document.text())

    def test_a_value_of_many_paragraphs_does_not_slow_the_document_down(self):
        document = self.session().open()
        started = time.monotonic()
        self.assertEqual(document.replace("{{nom}}", "\r" * 255)["count"], 3)
        self.assertEqual(document.replace("{{prenom}}", "Marie")["count"], 3)
        self.assertLess(time.monotonic() - started, 3)

    def test_refuses_a_damaged_template_instead_of_losing_text(self):
        """Les deux moteurs ouvrent sans erreur la plupart de ces modèles, avec un document vide ou incomplet."""
        session = self.session()
        for damage, template in damaged_templates(TEMPLATE, HARD_CASES).items():
            with self.subTest(damage), self.assertRefused("corrupted-template"):
                session.open(template)
        self.assertEqual(session.open().replace("{{nom}}", "Dupont")["count"], 3)
        self.assertNothingSensitiveInLogs()

    def test_fills_a_dotx_as_the_docx_of_the_same_content(self):
        """Dans Word non plus, ni le texte ni la mise en page n'en changent."""
        session = self.session()

        def fill(docx, template, **arguments):
            document = session.open(template, **arguments)
            self.assertTrue(document.replace("{{nom}}", "Dupont")["found"])
            parts = check_same.content(io.BytesIO(document.save()))
            # Le service refuse le PDF de l'autre modèle, qui contient des modifications suivies.
            if docx is TEMPLATE:
                parts["PDF"] = without_dates(document.export())
            document.close()
            return parts

        for name, docx in {"template": TEMPLATE, "limites": HARD_CASES}.items():
            usual = fill(docx, docx)
            for kind, template in {"docx": docx, "dotx": as_kind(docx, "dotx")}.items():
                for method in ("Open", "Add"):
                    filled = fill(docx, template, method=method, extension=kind)
                    with self.subTest(name, kind=kind, method=method):
                        changed = [part for part in usual.keys() | filled.keys() if usual.get(part) != filled.get(part)]
                        self.assertEqual(changed, [])

    def test_a_new_document_keeps_the_properties_that_word_keeps(self):
        """L'auteur n'en est pas : Word met à sa place son utilisateur, que le service ne connaît pas."""
        names = 'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"'
        created = f'<dcterms:created {names} xsi:type="dcterms:W3CDTF">2020-01-02T03:04:05Z</dcterms:created>'
        end, history = b"</cp:coreProperties>", f"<cp:revision>7</cp:revision>{created}".encode()
        docx = with_properties(TEMPLATE, *CORE_PROPERTIES)
        docx = damaged(docx, "docProps/core.xml", lambda part: part.replace(end, history + end))
        session = self.session()
        for kind, template in {"docx": docx, "dotx": as_kind(docx, "dotx")}.items():
            for method in ("Open", "Add"):
                document = session.open(template, method=method, extension=kind)
                with zipfile.ZipFile(io.BytesIO(document.save())) as saved:
                    core = saved.read("docProps/core.xml")
                files = {"DOCX": core, "PDF": document.save(FileFormat=17)}
                document.close()
                case = f"titre.{kind} par {method} : propriétés gardées"
                with self.subTest(case):
                    kept = {name: [text for text in CORE_PROPERTIES if text.encode() in files[name]] for name in files}
                    self.assertEqual(kept, WORD_ANSWERS[case]["result"])
                    # Ses révisions repartent de 1, et il date du moment où il est créé.
                    first, old = b"<cp:revision>1</cp:revision>" in core, b">2020-01-02T03:04:05Z<" in core
                    self.assertEqual((first, old), (method == "Add", method == "Open"))

    def test_refuses_the_fields_that_word_updates_in_a_new_document(self):
        """Seulement si le modèle est un DOTX. Le moteur garderait leur ancien résultat."""
        session, reason = self.session(), "un champ que Word met à jour dans un nouveau document"
        updated, dates = (
            WORD_ANSWERS[f"{group}.dotx par Add : champs mis à jour"]["result"] for group in ("champs", "dates")
        )
        fields = {code: field(f" {code} ") for code in (*FIELDS, "PRINTDATE")}
        # Refusé dans tout modèle, car le moteur en perdrait la variable.
        del fields["DOCVARIABLE a"]
        for place, add in FIELD_PLACES.items():
            refused = {code for code in fields if code.split()[0] in updated[place] + dates[place]}
            for code in refused:
                template = as_kind(add(TEMPLATE, f"<w:p>{fields[code]}</w:p>"), "dotx")
                with self.subTest(place, code=code), self.assertRefused("not-compared", reason):
                    session.open(template, method="Add")
            kept = "".join(content for code, content in fields.items() if code not in refused)
            with self.subTest(place):
                session.open(as_kind(add(TEMPLATE, f"<w:p>{kept}</w:p>"), "dotx"), method="Add").close()
        everything = with_body(TEMPLATE, f"<w:p>{''.join(fields.values())}</w:p>")
        session.open(everything, method="Add").close()
        session.open(as_kind(everything, "dotx"), extension="dotx").close()
        for case, template in {
            "champ simple": with_body(TEMPLATE, f"<w:p>{simple_field('CREATEDATE')}</w:p>"),
            # Word le garde dans un pied de page, mais une zone de texte qui s'y trouve ne lui a pas été soumise.
            "zone de texte d'un pied de page": with_footer(
                TEMPLATE, f"<w:p><w:r>{text_box(f'<w:p>{field(" NUMPAGES ")}</w:p>')}</w:r></w:p>"
            ),
        }.items():
            with self.subTest(case), self.assertRefused("not-compared", reason):
                session.open(as_kind(template, "dotx"), method="Add")

    def test_refuses_a_template_whose_extension_announces_something_else(self):
        """Comme Word. Le service refuse aussi les macros, et d'ouvrir un DOTX que rien n'annonce."""
        session, errors = self.session(), {code: name for name, (_, code) in ERRORS.items()}
        templates = {"docx": TEMPLATE} | {kind: as_kind(TEMPLATE, kind) for kind in ("dotx", "docm", "dotm")}
        templates["doc"] = old_doc("Bonjour {{nom}}\r")
        for (kind, template), method in itertools.product(templates.items(), ("Open", "Add")):
            for extension in (*templates, "tmp"):
                case = f"Documents.{method}, {kind.upper()} nommé en .{extension}"
                arguments = {"method": method} | ({} if extension in ("doc", "tmp") else {"extension": extension})
                refusal = None
                if "scode" in WORD_ANSWERS[case]:
                    refusal = errors[WORD_ANSWERS[case]["scode"]], "."
                elif kind in ("docm", "dotm"):
                    refusal = "not-compared", "peut contenir des macros"
                elif kind == "dotx" and arguments == {"method": "Open"}:
                    refusal = "not-compared", "un DOTX sans l'extension .dotx"
                with self.subTest(case), self.assertRefused(*refusal) if refusal else contextlib.nullcontext():
                    session.open(template, **arguments).close()

    def test_refuses_a_template_that_the_engine_would_change(self):
        """Word ouvre ces modèles. Seuls les cinq derniers ne lui ont pas été soumis."""
        session = self.session()
        rich_text = '<w15:dataBinding xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>'
        nested = "<w:sdt><w:sdtContent>" * 128 + "<w:p/>" + "</w:sdtContent></w:sdt>" * 128
        for content, template in {
            **unsupported_templates(TEMPLATE),
            "un graphique sans classeur": with_chart(TEMPLATE, workbook=""),
            "un graphique d'un genre récent": with_recent_chart(TEMPLATE),
            "un document importé": with_body(TEMPLATE, "<w:altChunk/>"),
            "un sous-document": with_body(TEMPLATE, "<w:subDoc/>"),
            "un contrôle de contenu lié": with_body(TEMPLATE, control("<w:p/>", rich_text)),
            "plus de 256 éléments XML imbriqués": with_body(TEMPLATE, nested),
        }.items():
            with self.subTest(content), self.assertRefused("not-compared", content):
                session.open(template)

    def test_refuses_a_chart_that_the_engine_would_change(self):
        """Des bulles deviendraient des points de même taille. Un camembert en relief reste le même."""
        session = self.session()
        for kind in ("area3DChart", "bubbleChart", "ofPieChart", "surface3DChart"):
            with self.subTest(kind), self.assertRefused("not-compared", "que le moteur change en un autre"):
                session.open(with_chart(TEMPLATE, kind=kind))
        with self.assertRefused("not-compared", "aux étiquettes prises dans des cellules"):
            session.open(with_chart(TEMPLATE, labels=CELL_LABELS))
        link = b'Id="chartEx"'
        outside = damaged(
            with_recent_chart(TEMPLATE), LINKS, lambda part: part.replace(link, link + b' TargetMode="External"')
        )
        with self.assertRefused("not-compared", "un graphique d'un genre récent"):
            session.open(outside)
        session.open(with_chart(TEMPLATE, kind="pie3DChart"))

    def test_reads_only_once_a_chart_that_a_thousand_relations_share(self):
        """Sinon, un petit modèle hostile occuperait l'adaptateur moteur pendant des minutes."""

        def repeat(relations):
            link = re.search(rb'<Relationship Id="chart"[^>]*>', relations)[0]
            return relations.replace(link, b"".join(link.replace(b'"chart"', b'"c%d"' % n) for n in range(1000)))

        charts = damaged(with_recent_chart(with_chart(TEMPLATE)), LINKS, repeat)
        charts = damaged(charts, "word/charts/chart.xml", lambda part: part + b" " * 20_000_000)
        with self.assertRefused("not-compared", "un graphique d'un genre récent"):
            self.session().open(charts)

    def test_refuses_a_picture_that_the_engine_would_lose(self):
        """Il ne resterait rien de l'image dans le DOCX, et souvent un rectangle noir dans le PDF."""
        session = self.session()
        for name, content in LOST.items():
            with self.subTest(name), self.assertRefused("not-compared", "ni PNG, JPEG, GIF, SVG, WMF ou EMF, ni BMP"):
                session.open(with_picture(TEMPLATE, content))
        for name, linked in {"dessin": picture('r:link="image"'), "VML": old_picture('r:href="image"')}.items():
            with self.subTest(name), self.assertRefused("not-compared", "une image seulement liée à un fichier"):
                session.open(with_body(TEMPLATE, linked))
        # Word ne distingue pas les majuscules dans le nom d'un fichier de l'archive.
        renamed = damaged(with_picture(TEMPLATE, KEPT["PNG"]), LINKS, lambda part: part.replace(b"a/image", b"a/IMAGE"))
        with self.assertRefused("not-compared", "une image introuvable sous le nom que donne son lien, majuscules"):
            session.open(renamed)

    def test_keeps_the_common_pictures(self):
        session = self.session()
        for name, content in KEPT.items():
            template = with_picture(TEMPLATE, content)
            with self.subTest(name), zipfile.ZipFile(io.BytesIO(session.open(template).save())) as saved:
                self.assertTrue([part for part in saved.namelist() if part.startswith("word/media/")])

    def test_keeps_the_copy_of_a_picture_linked_to_a_file(self):
        """Word garde les deux si l'on insère l'image avec son lien."""
        kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
        file = f'<Relationship Id="file" Type="{kind}" Target="file:///C:/logo.png" TargetMode="External"/>'
        linked = with_picture(TEMPLATE, KEPT["PNG"], 'r:embed="image" r:link="file"')
        linked = damaged(linked, LINKS, lambda part: part.replace(b"</Rel", file.encode() + b"</Rel"))
        with zipfile.ZipFile(io.BytesIO(self.session().open(linked).save())) as saved:
            self.assertTrue([part for part in saved.namelist() if part.startswith("word/media/")])

    def test_wraps_the_text_around_a_drawing_in_an_old_format(self):
        """Word sépare par des espaces les nombres du contour, que les moteurs ne lisent qu'avec des virgules."""
        in_pairs = re.sub(r"(\S+) (\S+)", r"\1,\2", OUTLINE)
        session = self.session()
        for wrap in "tight", "through":
            for written in OUTLINE, OUTLINE.replace(" ", ","), in_pairs:
                with self.subTest(wrap, outline=written):
                    document = session.open(with_body(TEMPLATE, wrapped_drawing(wrap, written)))
                    # À côté du dessin, le texte prend plus de lignes, et finit sur une seconde page.
                    self.assertEqual(count_pages(document.export()), 2)
                    with zipfile.ZipFile(io.BytesIO(document.save())) as saved:
                        body = saved.read("word/document.xml").decode()
                    self.assertIn(f"<wp:wrap{wrap.title()} ", body)
                    points = re.findall(r'<wp:(?:start|lineTo) x="(-?\d+)" y="(-?\d+)"/>', body)
                    self.assertEqual(" ".join(map(" ".join, points)), OUTLINE)

    def test_rewrites_the_outlines_and_the_simple_fields_but_not_the_text(self):
        quoted = f'wrapcoords="{OUTLINE}"'
        line = f"<w:p>{simple_field('AUTHOR')}{text_in('Arial', quoted)}</w:p>"
        document = self.session().open(with_body(TEMPLATE, wrapped_drawing("tight", OUTLINE) + line))
        self.assertEqual(count_pages(document.export()), 2)
        self.assertTrue(document.body().endswith(quoted))
        body = parse(io.BytesIO(document.save()))["word/document.xml"]
        self.assertEqual([code.text for code in body.iter(W + "instrText")], ["AUTHOR"])

    def test_accepts_the_contents_that_the_engines_read_in_several_versions(self):
        """Word enregistre aussi un dessin, un format de numéro ou une police pour les logiciels plus anciens."""
        session = self.session()
        recent, old = b"</mc:Choice>", f"<mc:Fallback>{SHAPE}</mc:Fallback>".encode()
        drawing = damaged(HARD_CASES, "word/document.xml", lambda part: part.replace(recent, recent + old))
        self.assertIn("CAS-ZONE-TEXTE {{nom}}", session.open(drawing).text())

        font = versions("", '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>')
        run = f"<w:r><w:rPr>{font}</w:rPr><w:t>Bonjour</w:t></w:r>"
        self.assertTrue(session.open(with_body(TEMPLATE, f"<w:p>{run}</w:p>")).body().endswith("Bonjour"))

        format_name = '"001, 002, 003, ..."'
        number = versions(f'<w:numFmt w:val="custom" w:format={format_name}/>', '<w:numFmt w:val="decimal"/>')
        level = f'<w:lvl w:ilvl="0">{number}<w:lvlText w:val="%1"/></w:lvl>'
        numbering = f'<w:abstractNum w:abstractNumId="1">{level}</w:abstractNum><w:num w:numId="1">'
        numbered = with_part(TEMPLATE, "numbering", "numbering", f'{numbering}<w:abstractNumId w:val="1"/></w:num>')
        with zipfile.ZipFile(io.BytesIO(session.open(numbered).save())) as saved:
            self.assertIn(format_name.encode(), saved.read("word/numbering.xml"))

    def test_refuses_an_unusual_xml_prefix(self):
        """Word lit n'importe quel préfixe. Les moteurs perdraient sans le dire ce qui en porte un autre que le leur."""
        session = self.session()
        template = with_every_prefix(HARD_CASES)
        for prefix in PREFIXES:
            with self.subTest(prefix), self.assertRefused("not-compared", f"préfixe XML habituel, « {prefix} »"):
                session.open(with_other_prefix(template, prefix))
        self.assertEqual(session.open(template).replace("{{nom}}", "Dupont")["found"], True)
        smartart = with_smartart_text(TEMPLATE, drawing_paragraph("un"))
        with self.assertRefused("not-compared", "préfixe XML habituel, « dgm »"):
            session.open(with_other_prefix(smartart, "dgm", "word/diagrams/data.xml"))

    def test_refuses_only_the_fields_that_would_not_show_the_same_text_as_in_word(self):
        """Relevé dans Word, qui met certains champs à jour en ouvrant le modèle."""
        session = self.session()
        updated, locked = "un champ que Word met à jour", "une date verrouillée"
        nested, unknown = "une date dans le code d'un autre champ", "une date vide, ou qui contient un signe inhabituel"
        braces = " DATE \\@ &quot;'{{'d'}}'&quot; "
        for reason, content in (
            (updated, simple_field("SAVEDATE \\* MERGEFORMAT")),
            (updated, field(" AUTHOR ", attributes=' w:dirty="true"')),
            (updated, simple_field("AUTHOR", ' w:dirty="1"')),
            (locked, field(" DATE ", attributes=' w:fldLock="1"', result=OLD_DATE)),
            (locked, simple_field("time", ' w:fldLock="true"', OLD_DATE)),
            (nested, field(" IF ", field("DATE", result=OLD_DATE), ' = "" "" "" ', result=OLD_DATE)),
            (nested, field(" IF ", simple_field("TIME", result=OLD_DATE), ' = "" "" "" ', result=OLD_DATE)),
            (unknown, field(" DATE ")),
            (unknown, simple_field("DATE", result="")),
            (unknown, field(braces, result=OLD_DATE)),
        ):
            with self.subTest(content), self.assertRefused("not-compared", reason):
                session.open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
        accepted = field(" CREATEDATE ") + simple_field("MERGEFIELD DATE", ' w:dirty="0" w:fldLock="1"')
        template = with_settings(with_body(TEMPLATE, f"<w:p>{accepted}</w:p>"), '<w:updateFields w:val="false"/>')
        self.assertEqual(session.open(template).replace("{{nom}}", "Dupont")["count"], 5)

        # Word ne cherche pas dans un pied de page : peu importe ce qu'il y affichera.
        dates = field(braces, result=OLD_DATE) + simple_field(" DATE ", result="") + field(" TIME ", result="")
        saved = parse(io.BytesIO(session.open(with_footer(TEMPLATE, f"<w:p>{dates}</w:p>")).save())).values()
        codes = [code.text for part in saved for code in part.iter(W + "instrText")]
        self.assertEqual(codes, [html.unescape(braces), " DATE ", " TIME "])

    def test_keeps_the_dates_for_word_to_update(self):
        """Relevé dans Word, qui affiche la date du jour en ouvrant le modèle, puis en ouvrant le DOCX produit."""
        session, line = self.session(), b'<w:r><w:t xml:space="preserve">CAS-'
        code = 'DATE \\@ "d MMMM yyyy" \\* MERGEFORMAT'
        for kind in field, simple_field:
            dated_line = kind(f" {html.escape(code)} ", result=OLD_DATE).encode() + line
            template = HARD_CASES
            for part in ("document", "header1", "footer1", "footnotes1"):
                template = damaged(template, f"word/{part}.xml", lambda xml, new=dated_line: xml.replace(line, new))
            document = session.open(template)
            with self.subTest(kind.__name__):
                self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 6)
                with zipfile.ZipFile(io.BytesIO(document.save())) as docx:
                    parts = [html.unescape(docx.read(name).decode()) for name in docx.namelist() if "word/" in name]
                filled = [part for part in parts if "CAS-" in part]
                self.assertEqual(len(filled), 4)
                for kept in (code, "12 mars 2024", '<w:color w:val="112233"'):
                    self.assertEqual([part.count(kept) for part in filled], [part.count("CAS-") for part in filled])

    def test_refuses_to_search_for_a_text_that_word_could_find_in_a_date(self):
        """Word chercherait dans la date du jour, et le moteur dans l'ancienne."""
        date = field(" DATE ", result=OLD_DATE)
        before, between, after = (text_in("Arial", text) for text in ("Fait le&#160;", "_à_{{ville}}_[", "]"))
        document = self.session().open(with_body(TEMPLATE, f"<w:p>{before}{date}{between}{date}{after}</w:p>"))
        for text in ("2026", "12 mars 2024", "24_à_{{ville}}", "le\xa01", "{{ville}}_[23", "[2026]", "Dupont"):
            with self.subTest(text), self.assertRefused("not-compared", "une date"):
                document.replace(text, "x")
        for text, count in (("{{ville}}", 1), ("à_{{ville}}", 0), ("[mercredi]_", 0), ("{{nom}}", 3)):
            with self.subTest(text):
                self.assertEqual(document.replace(text, "Dupont")["count"], count)
        self.assertTrue(document.body().endswith("Fait le\xa012 mars 2024_à_Dupont_[12 mars 2024]"))

        in_two_pieces = field(" DATE ", result="<w:r><w:t>12</w:t><w:tab/><w:t>mars</w:t></w:r>")
        # Rien ne dit au moteur si la date, « 11 », commence au premier ou au deuxième chiffre de « 111 ».
        after_a_digit = (
            f"{text_in('Arial', '{1')}{field(' DATE ', result=text_in('Arial', '11'))}{text_in('Arial', '}')}"
        )
        for text, content in (("{{nom}}", in_two_pieces), ("{105}", after_a_digit)):
            with self.subTest(text), self.assertRefused("not-compared", "une date"):
                self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>")).replace(text, "x")

        in_footer = self.session().open(with_footer(TEMPLATE, f"<w:p>{date}</w:p>"))
        self.assertEqual(in_footer.replace("2024", "x")["count"], 0)

    def test_refuses_the_pdf_of_what_word_renders_in_another_way(self):
        """Relevé dans Word. Le DOCX reste possible."""

        def refuse(reason, template):
            document = self.session().open(template)
            for save in (document.export, lambda: document.save(FileFormat=17)):
                with self.assertRefused("not-compared", f"PDF d'un modèle qui contient {reason}"):
                    save()
            text = document.text()
            # Garder tous ces documents ouverts épuiserait la mémoire d'une petite machine.
            document.close()
            return text

        with ThreadPoolExecutor(4) as pool:
            refusals = [(case[0], pool.submit(refuse, *case)) for case in unprintable_templates(TEMPLATE)]
        for reason, docx_text in refusals:
            with self.subTest(reason):
                self.assertIn("{{nom}}", docx_text.result())

    def test_renders_the_fields_that_word_renders_as_they_are(self):
        document = self.session().open(printable_template(TEMPLATE))
        self.assertEqual(count_pages(document.export()), 1)

    def test_copies_the_properties_of_the_document_into_a_pdf_when_word_does(self):
        """Word le fait toujours avec SaveAs2, et seulement à la demande de l'application cliente avec un export."""
        document = self.session().open(with_properties(TEMPLATE, *CORE_PROPERTIES))
        with zipfile.ZipFile(io.BytesIO(document.save())) as docx:
            core = docx.read("docProps/core.xml")
        bare = [document.export(IncludeDocProps=value) for value in (False, *OMITTED)]
        complete = document.save(FileFormat=17), document.export(IncludeDocProps=True)
        for text in CORE_PROPERTIES:
            # Un PDF écrit ses propriétés deux fois, dans deux codages.
            twice = text.encode(), text.encode("utf-16-be").replace(b"\0", b"\\000")
            with self.subTest(text):
                self.assertEqual([form in pdf for pdf in bare for form in twice], [False] * 6)
                self.assertEqual([form in pdf for pdf in complete for form in twice], [True] * 4)
                self.assertIn(text.encode(), core)

    def test_refuses_the_pdf_of_a_symbol_that_the_engine_cannot_draw(self):
        """Les polices de Wine n'ont pas tous les symboles de Word. Elles en dessinent quelques-uns autrement, dont ′ et
        les morceaux de grandes parenthèses. Carlito, livrée avec le moteur, n'en a aucun. Le DOCX reste possible."""
        session = self.session()
        in_link = symbol("Wingdings 3", "F0E0")
        in_group = TEXT_BOXES["groupe"] % f"<w:p>{symbol('Webdings', 'F061')}</w:p>"
        for font, template in (
            ("Wingdings", with_body(TEMPLATE, f"<w:p>{symbol('Wingdings', 'F047')}</w:p>")),
            ("Wingdings", with_body(TEMPLATE, f"<w:p>{symbol('Wingdings', 'F085')}</w:p>")),
            ("Wingdings", with_body(TEMPLATE, f"<w:p>{text_in('Wingdings', 'J')}</w:p>")),
            ("wingdings", with_footer(TEMPLATE, f"<w:p>{symbol('wingdings', 'F028')}</w:p>")),
            ("Wingdings 2", with_body(TEMPLATE, control(f"<w:p>{symbol('Wingdings 2', 'F052')}</w:p>"))),
            ("Webdings", with_footer(TEMPLATE, in_group)),
            ("Symbol", with_body(TEMPLATE, f"<w:p>{symbol('Symbol', 'F0A2')}</w:p>")),
            ("SYMBOL", with_body(TEMPLATE, f"<w:p>{text_in('SYMBOL', '\uf0e6')}</w:p>")),
            ("Webdings", with_bullet(TEMPLATE, "Webdings", "\uf061")),
            ("Inconnue", with_body(TEMPLATE, f"<w:p>{text_in('Inconnue', '\uf041')}</w:p>")),
            ("Calibri", with_body(TEMPLATE, f"<w:p>{text_in('Calibri', '\ue000')}</w:p>")),
            ("Carlito", with_body(TEMPLATE, f"<w:p>{text_in('Carlito', '\uf0fc')}</w:p>")),
            ("Wingdings 3", with_body(TEMPLATE, f'<w:p><w:hyperlink w:anchor="a">{in_link}</w:hyperlink></w:p>')),
        ):
            with self.subTest(font):
                document = session.open(template)
                with self.assertRefused("not-compared", f"PDF d'un symbole en {font} que le moteur ne sait pas"):
                    document.export()
                self.assertIn("{{nom}}", document.text())

    def test_sees_the_symbols_of_every_content_control(self):
        """Les moteurs donnent à part le texte d'une case à cocher, d'une liste, d'une date ou d'un contrôle dans un
        lien."""
        tick = symbol("Wingdings 2", "F052")
        check_box = control(tick, CHECK_BOX)
        others = [control(tick, kind) for kind in ("", "<w:comboBox/>", "<w:dropDownList/>", "<w:date/>")]
        in_link = f'<w:hyperlink w:anchor="a">{check_box}</w:hyperlink>'
        for content in (check_box, *others, control(check_box), in_link):
            with self.subTest(content):
                document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
                with self.assertRefused("not-compared", "PDF d'un symbole en Wingdings 2 que le moteur ne sait pas"):
                    document.export()

    def test_sees_the_symbols_of_a_content_control_in_a_text_box_or_a_note(self):
        """Avec un paragraphe, les moteurs donnent aussi les contrôles de ses zones de texte et de ses notes."""
        content = control(f"<w:p>{symbol('Wingdings 2', 'F052')}</w:p>")
        for place, template in {
            "zone de texte": with_body(TEMPLATE, f"<w:p><w:r>{text_box(content)}</w:r></w:p>"),
            "note": with_note(TEMPLATE, content),
        }.items():
            document = self.session().open(template)
            with self.subTest(place), self.assertRefused("not-compared", "PDF d'un symbole en Wingdings 2 que le"):
                document.export()

    def test_refuses_the_pdf_of_a_symbol_that_the_engine_replaces_with_a_space(self):
        """Il prend le plus petit carré de Wingdings pour une espace insécable, et ↑ en Symbol pour un trait d'union
        conditionnel."""
        for font, code, run in (
            ("Wingdings", "U+00A0", symbol("Wingdings", "F0A0")),
            ("webdings", "U+00A0", text_in("webdings", "\u00a0")),
            ("Symbol", "U+F0AD", text_in("Symbol", "\uf0ad")),
        ):
            with self.subTest(font):
                document = self.session().open(with_body(TEMPLATE, f"<w:p>{run}</w:p>"))
                with self.assertRefused("not-compared", f"PDF d'un texte en {font} qui contient {code}, que le moteur"):
                    document.export()

    def test_refuses_the_pdf_of_a_symbol_in_capitals(self):
        """Les moteurs mettent aussi son code en majuscules : ✓, qui a celui de « ü », devient le symbole de « Ü »."""
        tick, in_capitals = symbol("Wingdings", "F0FC"), "<w:rPr><w:caps/></w:rPr>"
        tick_in_capitals = symbol("Wingdings", "F0FC", "<w:caps/>")
        printed = with_body(TEMPLATE, f"<w:p>{tick}</w:p>")
        title = f'<w:p><w:pPr><w:pStyle w:val="Titre"/></w:pPr>{tick}</w:p>'
        for place, template in {
            "texte": with_body(TEMPLATE, f"<w:p>{tick_in_capitals}</w:p>"),
            "case à cocher": with_body(TEMPLATE, f"<w:p>{control(tick_in_capitals, CHECK_BOX)}</w:p>"),
            "pied de page": with_footer(TEMPLATE, f"<w:p>{text_in('Wingdings', 'q', '<w:smallCaps/>')}</w:p>"),
            "style": with_style(with_body(printed, title), "paragraph", "Titre", in_capitals),
            "groupe": with_style(with_body(printed, TEXT_BOXES["groupe"] % title), "paragraph", "Titre", in_capitals),
            "style de tableau": with_table(printed, tick),
            "puce": with_bullet(TEMPLATE, "Wingdings", "v", "<w:caps/>"),
            "marque de paragraphe": with_bullet(TEMPLATE, "Wingdings", "v", mark=in_capitals),
        }.items():
            document = self.session().open(template)
            with self.subTest(place), self.assertRefused("not-compared", "PDF d'un symbole en majuscules"):
                document.export()

    def test_refuses_a_symbol_that_the_engine_loses(self):
        """Dans un graphique, un SmartArt ou une formule, Word trouve sa police à un endroit que les moteurs effacent
        du DOCX."""
        symbols = '<a:sym typeface="Wingdings"/>'
        style, other_style = (
            f"<a:lstStyle><a:lvl1pPr><a:defRPr>{LATIN % font}</a:defRPr></a:lvl1pPr></a:lstStyle>"
            for font in ("Wingdings", "Segoe MDL2 Assets")
        )
        axis = f"<a:p><a:pPr><a:defRPr>{symbols}</a:defRPr></a:pPr></a:p>"
        for place, template in {
            "graphique": with_chart(TEMPLATE, title=drawing_paragraph("\uf0fc", symbols)),
            "SmartArt": with_smartart_text(TEMPLATE, drawing_paragraph("\uf0fc", LATIN % "Arial" + symbols)),
            "style de liste": with_chart(TEMPLATE, title=style + drawing_paragraph("ü")),
            "style, autre police": with_smartart_text(TEMPLATE, other_style + drawing_paragraph("\ue700")),
            "paragraphe sans texte": with_chart(TEMPLATE, title=axis),
            "formule": with_body(TEMPLATE, f"<w:p>{formula('<w:sym w:font="Wingdings" w:char="F0FC"/>')}</w:p>"),
        }.items():
            with self.subTest(place), self.assertRefused("not-compared", "une police de symboles, que le moteur perd"):
                self.session().open(template)

    def test_refuses_the_pdf_of_a_symbol_misdrawn_in_a_smartart_or_a_formula(self):
        latin = LATIN % "Wingdings"
        for place, paragraph in {
            "texte": drawing_paragraph("J", latin),
            "sans police": drawing_paragraph("\uf0fc"),
            "puce": drawing_paragraph("un", settings=BULLET % "J"),
            "police du paragraphe": drawing_paragraph("J", settings=f"<a:defRPr>{latin}</a:defRPr>"),
            "majuscules": drawing_paragraph("ü", latin, capitals=' cap="all"'),
            "majuscules du paragraphe": drawing_paragraph("ü", latin, '<a:defRPr cap="small"/>'),
        }.items():
            document = self.session().open(with_smartart_text(TEMPLATE, paragraph))
            with self.subTest(place), self.assertRefused("not-compared", "PDF d'un symbole en "):
                document.export()
        for text, capitals in ("J", ""), ("ü", "<w:caps/>"):
            content = formula(f"{in_font('Wingdings', capitals)}<m:t>{text}</m:t>")
            document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
            with self.subTest(content), self.assertRefused("not-compared", "PDF d'un symbole en "):
                document.export()

    def test_renders_a_symbol_next_to_a_text_in_capitals_in_a_smartart(self):
        title = drawing_paragraph("Titre", capitals=' cap="all"')
        tick = drawing_paragraph("ü", LATIN % "Wingdings", '<a:defRPr cap="all"/>', ' cap="none"')
        document = self.session().open(with_smartart_text(TEMPLATE, title + tick))
        self.assertEqual(count_pages(document.export()), 1)

    def test_renders_thousands_of_symbols_in_time(self):
        """Lire les majuscules de chaque symbole à part prendrait plus d'une minute."""
        tick = f"<w:p>{symbol('Wingdings', 'F0FC')}</w:p>"
        document = self.session().open(with_body(TEMPLATE, tick * 3000))
        started = time.monotonic()
        document.export()
        self.assertLess(time.monotonic() - started, 10)

    def test_renders_ticked_boxes_arrows_and_bullets(self):
        """Word écrit un symbole de plusieurs façons. Le journal ne dit pas ces polices manquantes."""
        ticked = (
            symbol("Wingdings", "F0FE")
            + symbol("WINGDINGS", "00FC")
            + text_in("Wingdings", "o ü")
            + text_in("Wingdings", "\uf0fc", "<w:caps/>")
        )
        arrows = symbol("Symbol", "F0AE") + text_in("symbol", "\uf0de") + symbol("Webdings", "F034")
        for fonts, template in (
            ({"Wingdings"}, with_body(TEMPLATE, f"<w:p>{ticked}</w:p>")),
            ({"Symbol", "Webdings"}, with_body(TEMPLATE, f"<w:p>{arrows}</w:p>")),
            ({"Wingdings"}, with_table(TEMPLATE, "<w:r><w:t>Titre</w:t></w:r>", ticked)),
            ({"Symbol"}, with_bullet(TEMPLATE, "Symbol", "\uf0b7")),
            ({"Wingdings"}, with_bullet(TEMPLATE, "Wingdings", "v")),
            ({"Wingdings"}, with_body(TEMPLATE, f"<w:p>{formula(in_font('Wingdings') + '<m:t>ü</m:t>')}</w:p>")),
        ):
            with self.subTest(fonts):
                document = self.session().open(template)
                skipped = len(read_log("proxy"))
                self.assertLessEqual(fonts, font_names(document.export()))
                (saved,) = read_log("proxy", skipped, 1)
                self.assertEqual(saved["missing_fonts"], [])

    def test_renders_the_symbols_that_a_text_font_lacks(self):
        for template in (
            with_body(TEMPLATE, f"<w:p>{text_in('Calibri', '\U0001f600 ☒ ✓')}</w:p>"),
            with_bullet(TEMPLATE, "Courier New", "o"),
        ):
            self.assertEqual(count_pages(self.session().open(template).export()), 1)

    def test_renders_a_check_box_like_the_same_character_elsewhere(self):
        """Pour ces signes en Segoe UI Symbol, dans une case à cocher, les moteurs ont une police à part. L'image ne l'a
        pas : ils prendraient dans une autre police le dessin d'un autre signe, tel que « $ »."""
        for character in "☐☑○◉":
            run = text_in("Segoe UI Symbol", character)
            alone, in_box = (
                font_names(self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>")).export())
                for content in (run, control(run, CHECK_BOX))
            )
            with self.subTest(character):
                self.assertEqual(in_box, alone)

    def test_refuses_the_pdf_of_an_invisible_character_that_word_draws(self):
        for character in "\u00ad\u2028\u2029":
            with self.subTest(ascii(character)):
                document = self.session().open()
                document.replace("{{nom}}", f"Du{character}pont")
                with self.assertRefused("not-compared", "PDF d'un texte en Calibri qui contient U+"):
                    document.export()
                self.assertIn(f"Du{character}pont", document.text())

    def test_logs_the_fonts_missing_from_a_pdf(self):
        """Le moteur ne reconnaît pas « CALIBRI »."""
        fonts = ("CALIBRI", "CARLITO", "Une police au nom interminable {{nom}}")
        content = "".join(map(text_in, fonts)) + simple_field("AUTHOR", result=text_in("Aptos"))
        content += control(text_in("Verdana"), "<w:date/>")
        document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
        skipped = len(read_log("proxy"))
        self.assertEqual(count_pages(document.export()), 1)
        document.save()
        pdf, docx = read_log("proxy", skipped, 2)
        self.assertEqual(pdf["missing_fonts"], ["Aptos", "CALIBRI", "Une police au nom interminable ", "Verdana"])
        self.assertNotIn("missing_fonts", docx)

    def test_finds_the_font_of_a_text_box_even_in_a_group(self):
        """Les moteurs ne donnent pas le texte des groupes. Ici, chaque police dit où est son texte."""
        boxes = [box % f"<w:p>{text_in(place)}</w:p>" for place, box in TEXT_BOXES.items()]
        document = self.session().open(with_body(TEMPLATE, "".join(boxes)))
        for value in ("Dupont", "Durand"):
            document.replace("{{nom}}", value)
            skipped = len(read_log("proxy"))
            document.export()
            (pdf,) = read_log("proxy", skipped, 1)
            self.assertEqual(pdf["missing_fonts"], sorted(TEXT_BOXES))
        self.assertEqual(len(leftovers()), 2)

    def test_finds_the_fonts_of_a_smartart_and_of_a_formula(self):
        """Les moteurs ne donnent pas non plus ce texte. Une police du thème, « +mn-lt », n'a pas à être signalée."""
        smartart, theme = (drawing_paragraph("un", LATIN % font, BULLET % "ü") for font in ("SmartArt", "+mn-lt"))
        template = with_body(TEMPLATE, f"<w:p>{formula(in_font('formule') + '<m:t>x</m:t>')}</w:p>")
        document = self.session().open(with_smartart_text(template, smartart + theme))
        skipped = len(read_log("proxy"))
        self.assertEqual(count_pages(document.export()), 1)
        (pdf,) = read_log("proxy", skipped, 1)
        self.assertEqual(pdf["missing_fonts"], ["SmartArt", "formule"])

    def test_reads_the_groups_of_four_documents_at_a_time(self):
        """Avec un second moteur pour chacun des vingt documents permis, la mémoire ne suffirait pas."""
        documents = [self.session().open(GROUPED) for _ in range(8)]
        counts = []
        with ThreadPoolExecutor() as pool:
            exports = [pool.submit(document.export) for document in documents]
            while not all(export.done() for export in exports):
                # Chacun a sa copie. Compter les processus compterait aussi ceux que docbuilder est en train de lancer.
                counts.append(in_engine("ls /tmp/*/*/groups.docx 2>/dev/null || true").count("groups.docx"))
        self.assertEqual({count_pages(export.result()) for export in exports}, {1})
        self.assertIn(max(counts), range(1, 5))

    def test_logs_the_missing_fonts_that_make_a_pdf_refused(self):
        """L'administrateur sait ainsi lesquelles ajouter."""
        content = text_in("Aptos") + symbol("Wingdings", "F04A") + symbol("Webdings", "F061") + symbol("Symbol", "F0B7")
        document = self.session().open(with_body(TEMPLATE, f"<w:p>{content}</w:p>"))
        skipped = len(read_log("proxy"))
        with self.assertRefused("not-compared", "PDF d'un symbole en Wingdings que le moteur ne sait pas dessiner"):
            document.export()
        (refused,) = read_log("proxy", skipped, 1)
        self.assertEqual(refused["missing_fonts"], ["Aptos", "Webdings", "Wingdings"])

    def test_finds_the_font_of_the_number_of_a_paragraph(self):
        """Le moteur la prend dans la liste, sinon dans la marque de paragraphe, sinon dans le style."""
        for fonts in ("Style", "Marque", "Liste"), ("Style", "Marque"), ("Style",):
            with self.subTest(fonts[-1]):
                document = self.session().open(with_number(TEMPLATE, *fonts))
                skipped = len(read_log("proxy"))
                self.assertEqual(count_pages(document.export()), 1)
                (pdf,) = read_log("proxy", skipped, 1)
                self.assertEqual(pdf["missing_fonts"], [fonts[-1]])

    def test_renders_six_fonts_of_word_with_others_of_the_same_width(self):
        """Le journal ne les dit donc pas manquantes."""
        replacements = {
            "Arial": "Liberation Sans",
            "Arial Narrow": "Liberation Sans Narrow",
            "Calibri": "Carlito",
            "Cambria": "Caladea",
            "Courier New": "Liberation Mono",
            "Times New Roman": "Liberation Serif",
        }
        document = self.session().open(with_body(TEMPLATE, f"<w:p>{''.join(map(text_in, replacements))}</w:p>"))
        skipped = len(read_log("proxy"))
        self.assertLessEqual(set(replacements.values()), font_names(document.export()))
        (saved,) = read_log("proxy", skipped, 1)
        self.assertEqual(saved["missing_fonts"], [])

    def test_refuses_a_protected_template_unless_its_protection_is_off(self):
        """Le moteur traduit la protection « trackedChanges », même inactive, par un suivi des modifications."""
        session = self.session()
        for kind, enforced in (("trackedChanges", 1), ("trackedChanges", 0), ("comments", 1), ("forms", 1)):
            protection = f'<w:documentProtection w:edit="{kind}" w:enforcement="{enforced}"/>'
            with self.subTest(protection), self.assertRefused("not-compared", "une protection"):
                session.open(with_settings(TEMPLATE, protection))
        document = session.open(with_settings(TEMPLATE, '<w:documentProtection w:edit="readOnly" w:enforcement="0"/>'))
        document.replace("{{nom}}", "Dupont")
        self.assertIn("Patient : {{prenom}} Dupont", document.text())

    def test_a_document_only_works_in_its_session_until_it_is_closed(self):
        session, other = Session(), self.session()
        document = session.open()
        stolen = Document(other, document.path.replace(session.path, other.path))
        for operation in (lambda: stolen.replace("{{nom}}", "x"), stolen.save, stolen.close):
            with self.assertRefused("unknown-document"):
                operation()
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 3)

        document.close()
        for operation in (
            lambda: document.replace("{{nom}}", "x"),
            lambda: document.replace("{{nom}}", "^t"),
            document.save,
            lambda: document.save(FileFormat=99),
            document.close,
            lambda: document.close(SaveChanges=-1),
        ):
            with self.assertRefused("unknown-document"):
                operation()

        session.quit()
        for operation in (session.open, document.save, session.quit):
            with self.assertRefused("unknown-session"):
                operation()

    def test_simultaneous_sessions_and_documents_do_not_mix(self):
        def fill(name):
            session = Session()
            documents = {f"{name}{number}": session.open() for number in range(2)}
            for placeholder in ("{{prenom}}", "{{nom}}", "{{telephone}}"):
                for value, document in documents.items():
                    document.replace(placeholder, value)
            filled = {value: document.text() for value, document in documents.items()}
            session.quit()
            return filled

        with ThreadPoolExecutor() as pool:
            for filled in pool.map(fill, ("S1-", "S2-", "S3-", "S4-")):
                for value, text in filled.items():
                    self.assertNotIn("{{", text)
                    self.assertEqual(set(re.findall(r"S\d-\d", text)), {value})

    def test_a_replacement_sent_again_after_a_cut_connection_is_applied_once(self):
        session = self.session()
        document = session.open()
        document.replace("{{nom}}", "<{{nom}}>", wait=False)
        self.assertEqual(session.repeat(), {"found": True, "count": 3})
        self.assertIn("Nous avons reçu {{prenom}} <{{nom}}> ", document.text())

    def test_a_search_sent_again_after_a_cut_connection_moves_only_once(self):
        session = self.session()
        document = session.open()
        document.find("{{nom}}", wait=False)
        self.assertEqual(session.repeat(), {"found": True})
        self.assertEqual([document.find("{{nom}}")["found"] for _ in range(3)], [True, True, False])

    def test_a_value_sent_again_after_a_cut_connection_is_typed_only_once(self):
        session = self.session()
        document = session.open()
        document.find("{{nom}}")
        document.type("<{{nom}}>", wait=False)
        self.assertEqual(session.repeat(), {})
        self.assertEqual([document.find("{{nom}}")["found"] for _ in range(3)], [True, True, False])
        self.assertIn("Patient : {{prenom}} <{{nom}}>\r", document.body())

    def test_every_operation_sent_again_gets_the_same_answer(self):
        session = Session()
        document = session.open()
        self.assertOpenedOnce(document, session.repeat())
        self.assertEqual(document.replace("{{nom}}", "<{{nom}}>"), session.repeat())
        docx = document.save()
        self.assertEqual(texts(io.BytesIO(session.repeat())), texts(io.BytesIO(docx)))
        self.assertEqual(count_pages(document.export()), count_pages(session.repeat()))
        (pdf, settings), (same_pdf, same_settings) = document.print(Copies=2, Collate=False), session.repeat()
        self.assertEqual((without_dates(pdf), settings), (without_dates(same_pdf), same_settings))
        for name, operation in (
            ("corrupted-template", lambda: session.open(b"pas un zip")),
            ("not-compared", lambda: document.replace("{{nom}}", "^t")),
            ("value-too-long", lambda: document.replace("{{nom}}", "a" * 256)),
            ("invalid-request", lambda: document.send("save", b"{")),
        ):
            for attempt in (operation, session.repeat):
                with self.subTest(name), self.assertRefused(name):
                    attempt()
        self.assertEqual((document.close(), session.repeat()), ({}, {}))
        for attempt in (document.save, session.repeat):
            with self.assertRefused("unknown-document"):
                attempt()
        self.assertEqual((session.quit(), session.repeat()), ({}, {}))

    def test_an_operation_sent_again_too_early_waits_for_the_first_one(self):
        session = self.session()
        with ThreadPoolExecutor() as pool:
            opening = pool.submit(session.open)
            time.sleep(0.1)
            answer = session.repeat()
        document = opening.result()
        self.assertOpenedOnce(document, answer)

        document.replace("{{nom}}", "<{{nom}}>", wait=False)
        with ThreadPoolExecutor(8) as pool:
            answers = list(pool.map(lambda _: session.repeat(), range(8)))
        self.assertEqual(answers, [{"found": True, "count": 3}] * 8)
        self.assertIn("Nous avons reçu {{prenom}} <{{nom}}> ", document.text())

    def test_a_request_cut_before_its_end_does_not_count(self):
        session = self.session()
        skipped = len(read_log("proxy"))
        headers = {"Operation-Number": "1", "Content-Length": str(len(TEMPLATE))}
        call("POST", f"{session.path}/documents", TEMPLATE[:1000], headers, wait=False)
        read_log("proxy", skipped, 1)

        # Coupée dans ses en-têtes, juste avant Content-Length.
        headers = f"Authorization: Bearer {TOKEN}\r\nOperation-Number: 1\r\n"
        status, _, _ = send_raw(f"POST {session.path}/documents HTTP/1.1\r\n{headers}".encode(), end=True)
        self.assertEqual(status, 400)
        self.assertEqual(session.open().replace("{{nom}}", "Dupont")["count"], 3)

    def test_creating_a_session_again_keeps_its_documents(self):
        session = self.session()
        document = session.open()
        document.replace("{{nom}}", "Dupont")
        call("PUT", session.path, {"application": "word"})
        self.assertEqual(session.repeat(), {"found": True, "count": 3})
        self.assertIn("Dupont", document.text())

    def test_refuses_an_unexpected_number_and_changes_nothing(self):
        session = self.session()
        document = session.open()
        document.replace("{{nom}}", "<{{nom}}>")
        replacement, before = session.request, document.text()
        last = session.number
        session.request = replacement
        for number in (0, 1, last - 1, last, last + 2, -1, "", "un", f"0{last + 1}", f"{last + 1}.0"):
            with self.subTest(number=number), self.assertRefused("unexpected-number", f"est {last + 1}"):
                session.repeat(number=number)
        with self.assertRefused("unexpected-number", f"est {last + 1}"):
            call("POST", *replacement)
        self.assertEqual(document.text(), before)
        self.assertEqual(session.send(*replacement), {"found": True, "count": 3})

    def test_a_refused_request_sent_again_does_not_fill_the_memory(self):
        def used():
            """Mémoire de tous les processus du proxy, en Mo."""
            lines = run_in("proxy", "sh", "-c", "grep -hs VmRSS /proc/[0-9]*/status || true").splitlines()
            return sum(int(line.split()[1]) for line in lines) / 1000

        session = self.session()
        before = used()
        with self.assertRefused("not-compared"):
            session.quit(Unknown="x" * 5_000_000)
        for _ in range(20):
            with self.assertRefused("not-compared"):
                session.repeat()
        self.assertLess(used() - before, 50)

    def test_refuses_what_was_never_compared_to_word_and_changes_nothing(self):
        session = self.session()
        document = session.open()
        before = document.text()
        for argument, value in (
            ("MatchWholeWord", True),
            ("MatchWildcards", True),
            ("MatchSoundsLike", True),
            ("MatchAllWordForms", True),
            ("Forward", False),
            ("Wrap", 2),
            # Python tient True pour égal à 1, une valeur acceptée.
            ("Wrap", True),
            ("Format", True),
            ("Replace", 1),
            ("Replace", None),
            ("object", "Range"),
            ("MatchPrefix", True),
            ("FindText", ""),
            ("FindText", "^p"),
            ("FindText", "deux\tmots"),
            ("FindText", "deux\vlignes"),
            ("FindText", '"nom"'),
            ("FindText", "nom\u2011usuel"),
            ("FindText", "اسم"),
            ("FindText", "x" * 256),
            ("FindText", None),
            ("ReplaceWith", "caractère interdit \x01"),
            ("ReplaceWith", 12),
            *(
                ("ReplaceWith", code)
                for code in ("^", "a^", "^t", "^l", "^s", "^x", "^c", "^13", "^0233", "^P", "^ b", "^\r", "^^^")
            ),
        ):
            with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                document.replace(**{"find": "{{nom}}", "value": "Dupont", argument: value})
        for find, match_case in (
            ("nom", None),
            *((find, False) for find in ("nom", "É", " {{nom}}", "{{µ}}", "{{İ}}", "{{ſ}}")),
        ):
            with self.subTest("casse ignorée", find=find), self.assertRefused("not-compared", "MatchCase"):
                document.replace(find, "Dupont", MatchCase=match_case)
        for find, match_case in (
            ("{{nom}}", False),
            ("{{1}}", False),
            ("{{nom usuel}}", True),
            ("{{nom-usuel}}", True),
        ):
            with self.subTest("^&", find=find), self.assertRefused("not-compared", "ReplaceWith"):
                document.replace(find, "^&", MatchCase=match_case)
        for argument, value, operation in (
            # Formats que Word connaît, puis nombres qu'il refuse avec une autre erreur que celle d'un format inconnu.
            *(("FileFormat", number, document.save) for number in (-1, 0, 6, 15, 18, 26, 28, 101, 32768)),
            ("FileFormat", None, document.save),
            ("ExportFormat", 18, document.export),
            ("ExportFormat", None, document.export),
            ("From", True, document.export),
            ("To", True, document.export),
            ("method", "SaveAs", document.save),
            *(
                (argument, value, leave)
                for argument, value in (("SaveChanges", -1), ("OriginalFormat", 12), ("OriginalFormat", True))
                for leave in (document.close, session.quit)
            ),
            ("RouteDocument", "non", document.close),
        ):
            with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                operation(**{argument: value})
        for operation, arguments, argument in (
            ("replace", {"FindText": "{{nom}}", "ReplaceWith": "Dupont"}, "Replace"),
            ("close", {}, "SaveChanges"),
            ("undo", {}, "opération"),
        ):
            with self.subTest(operation), self.assertRefused("not-compared", argument):
                document.send(operation, arguments)
        for argument, value in (("method", "New"), ("method", ""), ("extension", "doc"), ("Visible", "False")):
            with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                session.open(**{argument: value})
        self.assertEqual(document.text(), before)

    def test_refuses_an_unknown_format_with_the_error_of_each_method(self):
        """Codes relevés dans Word : docs/compatibility-matrix.md."""
        document = self.session().open()
        for number in (27, 29, 100, 102, 32767):
            with self.subTest("SaveAs2", number=number), self.assertRefused("unknown-save-format"):
                document.save(FileFormat=number)
        for number in (-1, 0, 12, 16, 19, 32768):
            with self.subTest("ExportAsFixedFormat", number=number), self.assertRefused("unknown-export-format"):
                document.export(ExportFormat=number)

    def test_accepts_the_other_arguments_of_a_save_only_omitted_or_at_their_default_value(self):
        """Dans Word, omettre ces arguments ou donner leur valeur par défaut revient au même."""
        document = self.session().open()
        self.assertEqual(texts(io.BytesIO(document.save(**SAVE_AS_DEFAULTS))), texts(io.BytesIO(TEMPLATE)))
        self.assertEqual(count_pages(document.save(FileFormat=17, **SAVE_AS_DEFAULTS)), 1)
        others = {name: not value if isinstance(value, bool) else 65535 for name, value in SAVE_AS_DEFAULTS.items()}
        others["AddToRecentFiles"] = 2
        exports = {"OptimizeFor": 1, "Range": 3, "From": 2, "To": 2, "Item": 7, "CreateBookmarks": 1}
        flags = {"OpenAfterExport": True, "IncludeDocProps": 2, "KeepIRM": False, "DocStructureTags": False}
        flags |= {"BitmapMissingFonts": False, "UseISO19005_1": True}
        for save, values in ((document.save, others), (document.export, exports | flags)):
            for argument, value in values.items():
                with self.subTest(argument), self.assertRefused("not-compared", argument):
                    save(**{argument: value})
        for omitted in OMITTED:
            for argument in exports | flags:
                with self.subTest(argument, omitted=omitted):
                    self.assertEqual(count_pages(document.export(**{argument: omitted})), 1)
            self.assertEqual(count_pages(document.export(**dict.fromkeys(exports | flags, omitted))), 1)

    def test_gives_the_pages_to_print_of_the_document_as_it_is(self):
        """Ce sont celles du PDF. Le document reste le même."""
        document = self.session().open()
        blank = without_dates(document.print().pdf)
        document.replace("{{nom}}", "Dupont")
        before = document.text()
        filled = without_dates(document.print().pdf)
        self.assertNotEqual(filled, blank)
        self.assertEqual(filled, without_dates(document.export()))
        self.assertEqual(document.text(), before)

    def test_reads_the_number_of_copies_like_word(self):
        """Qui le lit aussi dans un texte."""
        document = self.session().open()
        for copies, count in ((1, 1), (32767, 32767), ("2", 2), ("0000012", 12), (True, 1)):
            with self.subTest(copies):
                self.assertEqual(document.print(Copies=copies).settings["copies"], count)
        for name, *values in (
            ("wrong-number-of-copies", 0, -1, 32768, "0", "32768", "9" * 5000),
            ("not-a-number", "abc", "deux"),
            # D'un texte vide, Word imprime des exemplaires sans fin. De 2.6, il en fait 2.
            ("not-compared", "", " ", "-1", "2,5", 2.6, [2]),
        ):
            for copies in values:
                with self.subTest(copies), self.assertRefused(name, "Copies"):
                    document.print(Copies=copies)

    def test_keeps_the_last_collation_given(self):
        """Comme Word, qui assemble au départ. Elle vaut pour tous les documents de la session."""
        session = self.session()
        first, second = session.open(), session.open()
        for document, arguments, collate in (
            (first, {"Copies": 2}, True),
            (first, {"Copies": 2, "Collate": False}, False),
            (second, {"Copies": 2}, False),
            (second, {"Copies": 2, "Collate": True}, True),
            (first, {"Copies": 2, "Collate": 0}, False),
            (self.session().open(), {"Copies": 2}, True),
        ):
            with self.subTest(**arguments):
                settings = {"copies": 2, "collate": collate, "pages": [[1, 1, 1]]}
                self.assertEqual(document.print(**arguments).settings, settings)

    def test_chooses_the_same_pages_as_word(self):
        """Relevé dans Word le 29 décembre 2026, avec un document de cinq pages."""
        document = self.session().open(with_five_pages())
        whole = [1, 2, 3, 4, 5]
        for arguments, pages in (
            ({}, whole),
            ({"Range": 0}, whole),
            ({"Pages": "2"}, whole),
            ({"Range": 0, "Pages": "2"}, whole),
            ({"From": "2", "To": "3"}, whole),
            ({"Range": 3, "From": "2", "To": "3"}, [2, 3]),
            ({"Range": 3, "From": "2"}, [2, 3, 4, 5]),
            ({"Range": 3, "To": "2"}, [1, 2]),
            ({"Range": 3, "From": "4", "To": "2"}, [4, 3, 2]),
            ({"Range": 3, "From": "4", "To": "9"}, [4, 5]),
            ({"Range": 3, "From": "0", "To": "2"}, [1, 2]),
            ({"Range": 4, "Pages": "2"}, [2]),
            ({"Range": 4, "Pages": "2,4-5"}, [2, 4, 5]),
            ({"Range": 4, "Pages": "2, 4-5"}, [2, 4, 5]),
            ({"Range": 4, "Pages": "2;4-5"}, [2, 4, 5]),
            ({"Range": 4, "Pages": "4,2"}, [4, 2]),
            ({"Range": 4, "Pages": "2,2"}, [2, 2]),
            ({"Range": 4, "Pages": "5-4"}, [5, 4]),
            ({"Range": 4, "Pages": "4-9"}, [4, 5]),
            ({"Range": 4, "Pages": "-2"}, [1, 2]),
            ({"Range": 4, "Pages": "4-"}, [4, 5]),
            ({"PageType": 1}, [1, 3, 5]),
            ({"PageType": 2}, [2, 4]),
            ({"Range": 4, "Pages": "2-5", "PageType": 1}, [3, 5]),
        ):
            with self.subTest(**arguments):
                self.assertEqual(chosen_pages(document.print(**arguments).settings), pages)
        # En JSON, 1.0 est le même nombre que 1.
        self.assertEqual(chosen_pages(document.print(PageType=1.0).settings), [1, 3, 5])
        for arguments in (
            {"Range": 3},
            {"Range": 3, "From": "", "To": ""},
            {"Range": 4},
            {"Range": 4, "Pages": ""},
            {"Range": 4, "Pages": "abc"},
            # Word ne donne aucune erreur à ces deux-là, et n'imprime rien.
            {"Range": 3, "From": "8", "To": "9"},
            {"Range": 4, "Pages": "9"},
        ):
            with self.subTest(**arguments), self.assertRefused("no-page"):
                document.print(**arguments)

    def test_refuses_a_choice_of_pages_never_compared_to_word(self):
        """Dont les numéros par section, la sélection et la page courante."""
        document = self.session().open(with_five_pages())
        for argument, *choices in (
            ("Range", {"Range": 1}, {"Range": 2}, {"Range": 9}, {"Range": "3"}, {"Range": True}),
            ("Pages", *({"Range": 4, "Pages": pages} for pages in ("p2s1", "s2", "2,", "2 - 3", "2.5", "1-2-3", 3))),
            ("Pages", {"Range": 4, "Pages": "1," * 200 + "1"}),
            ("From", *({"Range": 3, "From": first} for first in ("p1s2", "1-2", "2,3", " 2", "abc", 2))),
            ("To", {"Range": 3, "To": "-2"}, {"Range": 3, "From": "1", "To": 2}),
            ("PageType", {"PageType": 3}, {"PageType": "1"}, {"PageType": True}),
            ("à l'envers", {"Range": 3, "From": "9", "To": "4"}, {"Range": 4, "Pages": "2,9-4"}),
        ):
            for arguments in choices:
                with self.subTest(**arguments), self.assertRefused("not-compared", argument):
                    document.print(**arguments)

    def test_chooses_pages_only_if_they_are_numbered_from_one(self):
        """Word suit les numéros imprimés, et les moteurs ne les donnent pas. Le document entier s'imprime toujours."""
        section = "<w:p><w:pPr><w:sectPr>{}</w:sectPr></w:pPr></w:p>"
        number = "<w:pgNumType {}/>"
        for first, second, is_numbered in (
            ("", "", True),
            (number.format('w:start="1"'), "", True),
            (number.format('w:fmt="decimal"'), number.format('w:fmt="decimal"'), True),
            ('<w:type w:val="continuous"/>', '<w:type w:val="nextPage"/>', True),
            (number.format('w:start="5"'), "", False),
            (number.format('w:start="0"'), "", False),
            ("", number.format('w:start="1"'), False),
            (number.format('w:fmt="lowerRoman"'), "", False),
            ("", number.format('w:fmt="numberInDash"'), False),
            (number.format('w:chapStyle="1" w:chapSep="hyphen"'), "", False),
            ("", '<w:type w:val="oddPage"/>', False),
            ("", '<w:type w:val="evenPage"/>', False),
        ):
            template = with_body(TEMPLATE, section.format(first) + section.format(second))
            document = self.session().open(template)
            with self.subTest(first=first, second=second):
                self.assertGreater(len(chosen_pages(document.print().settings)), 1)
                for choice in ({"Range": 4, "Pages": "1"}, {"Range": 3, "From": "1", "To": "1"}, {"PageType": 1}):
                    if is_numbered:
                        self.assertEqual(chosen_pages(document.print(**choice).settings)[0], 1)
                    else:
                        with self.assertRefused("not-compared", "numérote"):
                            document.print(**choice)

    def test_prints_the_whole_document_by_default(self):
        """Et refuse toute autre demande jamais comparée à Word."""
        document = self.session().open()
        whole = without_dates(document.print().pdf)
        # Les arguments qu'écrit la bibliothèque Word d'AutoIt pour tout imprimer.
        autoit = {"Background": False, "Item": 0, "PrintToFile": 0}
        for arguments in (
            PRINT_DEFAULTS,
            PRINT_DEFAULTS | autoit,
            *(dict.fromkeys(PRINT_DEFAULTS, no) for no in OMITTED),
        ):
            with self.subTest(**arguments):
                self.assertEqual(without_dates(document.print(**arguments).pdf), whole)
        for argument, *values in (
            ("Background", 2),
            ("Append", True),
            ("OutputFileName", "a.pdf"),
            ("Item", 1, 2, 4),
            ("PrintToFile", True),
            ("Collate", 2, "", "False"),
            ("ActivePrinterMacGX", "Imprimante"),
            ("ManualDuplexPrint", True),
            *((zoom, 1) for zoom in PRINT_DEFAULTS if zoom.startswith("PrintZoom")),
            ("FileName", ""),
        ):
            for value in values:
                with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                    document.print(**{argument: value})

    def test_refuses_to_print_a_document_whose_pdf_is_refused(self):
        reason, template = next(iter(unprintable_templates(TEMPLATE)))
        document = self.session().open(template)
        for ask in (document.export, document.print):
            with self.assertRefused("not-compared", f"PDF d'un modèle qui contient {reason}"):
                ask()

    def test_accepts_the_arguments_that_change_nothing_when_a_document_is_saved_or_closed(self):
        """Pour Word non plus, comme le montre tests/application_answers.py."""
        document = self.session().open()
        for value in (True, False, -1, 0, 1):
            with self.subTest("AddToRecentFiles", value=value):
                self.assertEqual(texts(io.BytesIO(document.save(AddToRecentFiles=value))), texts(io.BytesIO(TEMPLATE)))
                self.assertEqual(count_pages(document.save(FileFormat=17, AddToRecentFiles=value)), 1)
        for original_format, route_document in ((0, None), (1, False), (2, True), (None, False), (None, None)):
            arguments = {"OriginalFormat": original_format, "RouteDocument": route_document}
            with self.subTest(**arguments):
                session = Session()
                self.assertEqual(session.open().close(**arguments), {})
                self.assertEqual(session.quit(**arguments), {})

    def test_accepts_the_compatibility_mode_that_the_template_already_has(self):
        """Tout autre mode donne un autre document dans Word."""
        demands = [(file_format, asked) for file_format in (12, 16) for asked in (0, 11, 12, 14, 15, 65535)]
        for mode in (None, 11, 12, 14, 15):
            document = self.session().open(with_compatibility_mode(TEMPLATE, mode) if mode else TEMPLATE)
            for file_format, asked in demands:
                arguments = {"FileFormat": file_format, "CompatibilityMode": asked}
                case = f"modèle de mode {mode or 'aucun'}, format {file_format}, CompatibilityMode : {asked}"
                with self.subTest(case):
                    if WORD_ANSWERS[case]["result"]:
                        with zipfile.ZipFile(io.BytesIO(document.save(**arguments))) as docx:
                            kept = re.findall(rb'"compatibilityMode".*?w:val="(\d+)"', docx.read("word/settings.xml"))
                        self.assertEqual(kept, [b"%d" % (mode or 12)])
                    else:
                        with self.assertRefused("not-compared", "CompatibilityMode"):
                            document.save(**arguments)
            with self.subTest("pdf", mode=mode), self.assertRefused("not-compared", "CompatibilityMode"):
                document.save(FileFormat=17, CompatibilityMode=mode or 12)

    def test_refuses_a_compatibility_mode_when_that_of_the_template_is_unclear(self):
        setting = '<w:compatSetting w:name="compatibilityMode" w:val="%d"/>'
        for case, template in {
            "deux modes": with_settings(TEMPLATE, f"<w:compat>{setting % 12}{setting % 15}</w:compat>"),
            "réglages dont le nom n'a pas les majuscules du lien": damaged(
                with_compatibility_mode(TEMPLATE, 15),
                "word/_rels/document.xml.rels",
                lambda part: part.replace(b"settings.xml", b"Settings.xml"),
            ),
        }.items():
            document = self.session().open(template)
            for asked in (12, 15):
                with self.subTest(case, asked=asked), self.assertRefused("not-compared", "CompatibilityMode"):
                    document.save(CompatibilityMode=asked)

    def test_refuses_a_malformed_request(self):
        session = self.session()
        for content in (b"", b"{", b"[]", b"\xff", b"[" * 100_000):
            with self.subTest(content=content[:9]), self.assertRefused("invalid-request"):
                session.send(f"{session.path}/quit", content)
        with self.assertRefused("invalid-request", "identifiant"):
            call("PUT", "/v1/sessions/identifiant-trop-court", {"application": "word"})
        for headers, content in (
            ({"Content-Length": "deux"}, b"{}"),
            ({"Content-Length": "-1"}, b"{}"),
            ({"Transfer-Encoding": "chunked"}, b"2\r\n{}\r\n0\r\n\r\n"),
        ):
            with self.subTest(headers), self.assertRefused("invalid-request", "Content-Length"):
                call("POST", f"{session.path}/quit", content, headers)
        with self.assertRefused("not-compared", "application"):
            call("PUT", f"/v1/sessions/{secrets.token_hex(16)}", {"application": "excel"})

    def test_refuses_every_request_without_the_token(self):
        session = self.session()
        document = session.open()
        before = document.text()
        new = f"/v1/sessions/{secrets.token_hex(16)}"
        for method, path, content in (
            ("PUT", new, {"application": "word"}),
            ("POST", f"{session.path}/documents", TEMPLATE),
            ("POST", f"{document.path}/replace", {"FindText": "{{nom}}", "ReplaceWith": "Dupont"}),
            ("POST", f"{document.path}/save", {"method": "SaveAs2", "FileFormat": 12}),
            ("POST", f"{document.path}/close", {"SaveChanges": 0}),
            ("POST", f"{session.path}/quit", {"SaveChanges": 0}),
            ("POST", f"{session.path}/quit", b"{"),
            ("POST", "/v1/health", b""),
            ("GET", "/", b""),
            ("DELETE", session.path, b""),
            ("DUPONT", "/", b""),
        ):
            for authorization in (
                None,
                "",
                "Bearer",
                TOKEN,
                f"Basic {TOKEN}",
                f"Bearer {TOKEN[:-1]}",
                f"Bearer {TOKEN}0",
                "Bearer é",
            ):
                with self.subTest(method=method, path=path.replace(session.path, ""), authorization=authorization):
                    with self.assertRefused("unauthorized"):
                        call(method, path, content, authorization=authorization)
        self.assertEqual(document.text(), before)
        with self.assertRefused("unknown-session"):
            call("POST", f"{new}/documents", TEMPLATE)

    def test_a_caller_without_the_token_gets_the_answer_even_after_sending_a_large_template(self):
        for _ in range(5):
            with self.assertRefused("unauthorized"):
                call("POST", f"/v1/sessions/{secrets.token_hex(16)}/documents", bytes(30_000_000), authorization=None)

    def test_reveals_nothing_without_the_token(self):
        """Ni le logiciel ni sa version, et aucun écho d'une demande que la bibliothèque standard refuse elle-même."""
        common = {"Content-Type", "Content-Length", "Connection"}
        status, headers, content = send_raw(b"GET /v1/health HTTP/1.1\r\n\r\n")
        self.assertEqual((status, set(headers), json.loads(content)), (200, common, {"ready": True, "version": VERSION}))
        for request in (
            b"GET /Dupont HTTP/1.1\r\nConnection: close\r\n\r\n",
            b"Dupont\r\n\r\n",
            b"POST /Dupont\r\n\r\n",
            b"GET /Dupont HTTP/Dupont\r\n\r\n",
            b"GET /Dupont HTTP/2.0\r\n\r\n",
            b"GET /Dupont HTTP/1.1\r\n" + b"Dupont: Dupont\r\n" * 101 + b"\r\n",
        ):
            with self.subTest(request[:60]):
                status, headers, content = send_raw(request)
                self.assertEqual((status, set(headers)), (401, common | {"WWW-Authenticate"}))
                self.assertEqual(json.loads(content)["error"]["id"], "unauthorized")
                self.assertNotIn("Dupont", f"{headers}{content}")
        self.assertNothingSensitiveInLogs()

    def test_logs_each_operation_without_any_sensitive_data(self):
        skipped = len(read_log("proxy"))
        started = time.monotonic()
        call("GET", "/v1/health")
        session = Session()
        call("PUT", session.path, {"application": "word"})
        other = Session()
        document = session.open()
        session.open(HARD_CASES)
        document.replace("{{nom}}", "Dupont")
        session.repeat()
        document.replace("{{absent}}", "Martin")
        document.home()
        document.find("{{prenom}}")
        document.type("Durand")
        with self.assertRefused("not-compared"):
            document.type("Durand")
        docx = document.save()
        same_docx = session.repeat()
        pages = document.print().pdf
        with self.assertRefused("not-compared"):
            document.print(Pages="Durand 2")
        with self.assertRefused("not-a-number"):
            document.print(Copies="Durand")
        with self.assertRefused("not-compared"):
            document.replace("{{prenom}}", "Marie", Wrap=2)
        with self.assertRefused("not-compared"):
            session.repeat()
        with self.assertRefused("unexpected-number"):
            session.repeat(number=1)
        with self.assertRefused("not-compared"):
            document.send("Durand", {"Durand": "Durand"})
        with self.assertRefused("corrupted-template"):
            session.open(b"Bonjour")
        with self.assertRefused("invalid-request"):
            call("PUT", "/v1/sessions/Durand", {"application": "word"})
        with self.assertRefused("unauthorized"):
            wrong = f"Bearer {secrets.token_hex(32)}"
            call("POST", f"{document.path}/replace", {"FindText": "Durand"}, authorization=wrong)
        document.close()
        with self.assertRefused("unknown-document"):
            document.save()
        session.quit()
        session.repeat()
        with self.assertRefused("unknown-session"):
            session.open()
        with self.assertRefused("unknown-session"):
            call("POST", f"/v1/sessions/{secrets.token_hex(16)}/documents", TEMPLATE)
        other.quit()
        elapsed = time.monotonic() - started

        keys = ("operation", "session", "document", "bytes", "count", "repeated", "result")
        expected = [
            ("create", 1, None, None, None, None, "ok"),
            ("create", 1, None, None, None, None, "ok"),
            ("create", 2, None, None, None, None, "ok"),
            ("open", 1, 1, len(TEMPLATE), None, None, "ok"),
            ("open", 1, 2, len(HARD_CASES), None, None, "ok"),
            ("replace", 1, 1, None, 3, None, "ok"),
            ("replace", 1, 1, None, None, True, "ok"),
            ("replace", 1, 1, None, 0, None, "ok"),
            ("home", 1, 1, None, None, None, "ok"),
            ("find", 1, 1, None, None, None, "ok"),
            ("type", 1, 1, None, None, None, "ok"),
            ("type", 1, 1, None, None, None, "not-compared"),
            ("save", 1, 1, len(docx), None, None, "ok"),
            ("save", 1, 1, len(same_docx), None, True, "ok"),
            ("print", 1, 1, len(pages), None, None, "ok"),
            ("print", 1, 1, None, None, None, "not-compared"),
            ("print", 1, 1, None, None, None, "not-a-number"),
            ("replace", 1, 1, None, None, None, "not-compared"),
            ("replace", 1, 1, None, None, True, "not-compared"),
            ("replace", 1, 1, None, None, None, "unexpected-number"),
            (None, 1, None, None, None, None, "not-compared"),
            ("open", 1, None, len(b"Bonjour"), None, None, "corrupted-template"),
            ("create", None, None, None, None, None, "invalid-request"),
            (None, None, None, None, None, None, "unauthorized"),
            ("close", 1, 1, None, None, None, "ok"),
            ("save", 1, None, None, None, None, "unknown-document"),
            ("quit", 1, None, None, None, None, "ok"),
            ("quit", 1, None, None, None, True, "ok"),
            ("open", 1, None, len(TEMPLATE), None, None, "unknown-session"),
            ("open", None, None, len(TEMPLATE), None, None, "unknown-session"),
            ("quit", 2, None, None, None, None, "ok"),
        ]
        lines = read_log("proxy", skipped, len(expected))
        times = [datetime.fromisoformat(line.pop("time")) for line in lines]
        self.assertEqual(times, sorted(times))
        self.assertEqual({moment.utcoffset() for moment in times}, {timedelta(0)})
        durations = [line.pop("seconds") for line in lines]
        self.assertGreater(durations[3], 0, "ouverture du document")
        self.assertLess(sum(durations), elapsed)
        self.assertEqual([line.pop("missing_fonts") for line in lines if "missing_fonts" in line], [[]])
        first = lines[0]["session"]
        for line in lines:
            if "session" in line:
                line["session"] -= first - 1
        self.assertEqual(
            lines, [{key: value for key, value in zip(keys, line) if value is not None} for line in expected]
        )

        words = re.findall(r"\w{4,}", " ".join(line for part in texts(io.BytesIO(docx)).values() for line in part))
        self.assertIn("Dupont", words)
        # « document » est aussi une clé du journal.
        self.assertNothingSensitiveInLogs({*words, "Martin", "Marie", "Durand", "Bonjour"} - {"document"})

    def test_logs_where_an_unexpected_error_happened_but_not_its_message(self):
        """La trace habituelle de Python donne aussi le message, qui peut citer une demande ou un document."""
        for service, program, connect, request, leave, error in (
            # Un appelant coupe la connexion avant d'avoir tout envoyé.
            (
                "proxy",
                "/opt/proxy/proxy.py",
                "s = socket.create_connection(('127.0.0.1', 8080))",
                f"POST /Dupont HTTP/1.1\r\nAuthorization: Bearer {TOKEN}\r\nContent-Length: 9\r\n\r\n".encode(),
                "s.setsockopt(socket.SOL_SOCKET, socket.SO_LINGER, struct.pack('ii', 1, 0)); s.close()",
                "ConnectionResetError",
            ),
            # Une demande que le proxy n'envoie jamais.
            (
                "engine",
                "/opt/adapter/engine_adapter.py",
                "s = socket.socket(socket.AF_UNIX); s.connect('/run/comutator/engine.sock')",
                b"POST /Dupont HTTP/1.1\r\nContent-Length: Dupont\r\n\r\n",
                "s.recv(1)",
                "ValueError",
            ),
        ):
            with self.subTest(service):
                skipped = len(read_log(service))
                run_in(service, "python3", "-c", f"import socket, struct; {connect}; s.sendall({request}); {leave}")
                (line,) = read_log(service, skipped, 1)
                self.assertEqual((set(line), line["error"]), ({"time", "error", "at"}, error))
                self.assertRegex(" ".join(line["at"]), rf"^(/[\w./]+:\d+ )+{program}:\d+( /[\w./]+:\d+)*$")

    def test_answers_even_when_an_error_is_unexpected(self):
        """Ici, un faux moteur répond n'importe quoi à un remplacement. L'appelant peut ensuite continuer."""
        fake = """
import os, socket
os.chdir("/run/comutator")
with socket.socket(socket.AF_UNIX) as fake:
    fake.bind("fake.sock")
    fake.listen()
    os.rename("engine.sock", "real.sock")
    os.rename("fake.sock", "engine.sock")
    request = b""
    while b"/replace" not in request:
        with fake.accept()[0] as connection:
            # Le contrôle de santé de Docker se connecte aussi, mais repart sans rien demander.
            if request := connection.recv(65536):
                connection.sendall(b"HTTP/1.0 200 OK\\r\\n\\r\\nDupont")
                connection.shutdown(socket.SHUT_WR)
                while connection.recv(65536):
                    pass
"""
        session = self.session()
        document = session.open()
        skipped = len(read_log("proxy"))
        with ThreadPoolExecutor() as pool:
            faking = pool.submit(run_in, "engine", "timeout", "10", "python3", "-c", fake)
            wait_until(lambda: run_in("engine", "ls", "/run/comutator").split() == ["engine.sock", "real.sock"])
            try:
                with self.assertRefused("internal-error"):
                    document.replace("{{nom}}", "Dupont")
            finally:
                in_engine("mv /run/comutator/real.sock /run/comutator/engine.sock")
            faking.result()
        with self.assertRefused("internal-error"):
            session.repeat()

        def read_lines():
            # Le contrôle de santé de Docker échoue s'il passe entre la fin du faux moteur et le retour du vrai.
            return [line for line in read_log("proxy", skipped) if line.get("operation") != "health"]

        wait_until(lambda: len(read_lines()) == 3)
        error, *operations = read_lines()
        self.assertEqual(error["error"], "JSONDecodeError")
        self.assertEqual([operation["result"] for operation in operations], ["internal-error"] * 2)
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 3)

    def test_a_hundred_callers_can_connect_at_the_same_time(self):
        """Même si le proxy tarde à les recevoir. Au-delà de sa file d'attente, certains patientent ou sont coupés."""
        connect = "import socket; print(len([socket.create_connection(('localhost', 8080), 1) for _ in range(100)]))"
        compose("kill", "--signal", "STOP", "proxy")
        try:
            self.assertEqual(run_in("proxy", "timeout", "10", "python3", "-c", connect).strip(), "100")
        finally:
            compose("kill", "--signal", "CONT", "proxy")
        self.session()

    def test_closing_leaves_no_file_and_no_process(self):
        self.assertEqual(leftovers(), [])
        session = Session()
        document, _ = session.open(), session.open()
        self.assertEqual(len(leftovers()), 4)
        document.close()
        self.assertEqual(len(leftovers()), 2)
        for template in (b"pas un zip", damaged(TEMPLATE, "[Content_Types].xml")):
            with self.assertRefused("corrupted-template"):
                session.open(template)
        self.assertEqual(len(leftovers()), 2)
        session.quit()
        self.assertEqual(leftovers(), [])

    def test_the_engine_has_no_network_and_only_the_proxy_publishes_a_port(self):
        self.assertRegex(PROXY, r"^127\.0\.0\.1:\d+$")
        ports = compose("ps", "--format", "{{.Service}} {{.Ports}}").split("\n")
        self.assertCountEqual(ports, ["engine ", f"proxy {PROXY}->8080/tcp", ""])
        attempt = "import socket; print(socket.socket().connect_ex(('192.0.2.1', 80)))"
        self.assertEqual(run_in("engine", "python3", "-c", attempt).strip(), "101", "ENETUNREACH attendu")

    def test_the_address_and_the_port_can_be_chosen(self):
        others = {name: value for name, value in os.environ.items() if name != "COMUTATOR_PORT"}
        for settings, expected in (
            ({}, ("127.0.0.1", "9673")),
            ({"COMUTATOR_ADDRESS": "192.0.2.1", "COMUTATOR_PORT": "8765"}, ("192.0.2.1", "8765")),
        ):
            with self.subTest(settings):
                command = ["docker", "compose", "config", "--format", "json"]
                config = subprocess.run(command, env={**others, **settings}, capture_output=True, check=True).stdout
                (port,) = json.loads(config)["services"]["proxy"]["ports"]
                self.assertEqual((port["host_ip"], port["published"]), expected)

    def test_renders_with_the_fonts_of_the_site_after_a_restart(self):
        """Les polices d'essai sont livrées avec les deux moteurs. Carlito prend un nom inventé, et Open Sans celui de
        Wingdings, à la place de la police de Wine."""
        template = damaged(TEMPLATE, "word/styles.xml", lambda part: part.replace(b"Calibri", b"Xarlito"))
        lacking, hidden = (with_body(TEMPLATE, f"<w:p>{symbol('Wingdings', code)}</w:p>") for code in ("F04A", "F0A0"))

        def render_and_log():
            """Dit si le PDF contient la police, et quelles polices manquent d'après le journal."""
            skipped = len(read_log("proxy"))
            pdf = self.session().open(template).export()
            _, _, saved = read_log("proxy", skipped, 3)
            return "Xarlito" in font_names(pdf), saved["missing_fonts"]

        folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        folder.chmod(0o755)
        self.addCleanup(compose, "up", "--wait", "engine")
        self.enterContext(mock.patch.dict(os.environ, COMUTATOR_FONTS=str(folder)))
        compose("up", "--wait", "engine")
        for file, name, new_name in (
            ("crosextra/Carlito-Regular.ttf", "Carlito", "Xarlito"),
            ("opensans/OpenSans-Regular.ttf", "Open Sans", "Wingdings"),
        ):
            font = folder / f"{new_name}.ttf"
            compose("cp", f"engine:/usr/share/fonts/engine/{file}", str(font))
            content = font.read_bytes()
            for encoding in ("ascii", "utf-16-be"):
                content = content.replace(name.encode(encoding), new_name.encode(encoding))
            # La copie est en lecture seule, comme dans l'image.
            font.unlink()
            font.write_bytes(content)
        (folder / "abimee.ttf").write_bytes(b"Bonjour")

        self.assertEqual(render_and_log(), (False, ["Xarlito"]))
        compose("restart", "engine")
        compose("up", "--wait", "engine")
        self.assertEqual(render_and_log(), (True, []))
        self.assertIn("Wingdings", font_names(self.session().open(lacking).export()))
        with self.assertRefused("not-compared", "PDF d'un texte en Wingdings qui contient U+00A0"):
            self.session().open(hidden).export()

    def test_both_containers_are_locked_down_and_write_nothing_to_disk(self):
        # Un processus plante après avoir relevé sa limite de copie de la mémoire autant que possible.
        crash = (
            "import os; from resource import *; setrlimit(RLIMIT_CORE, getrlimit(RLIMIT_CORE)[1:] * 2); "
            "os.chdir('/dev/shm'); child = os.fork() or os.abort(); print(os.WCOREDUMP(os.waitpid(child, 0)[1]))"
        )
        for service in ("proxy", "engine"):
            with self.subTest(service):
                status = run_in(service, "cat", "/proc/1/status")
                self.assertRegex(status, r"\nUid:(\t10001){4}\nGid:(\t10001){4}\n")
                self.assertRegex(status, r"\nCapPrm:\t0+\nCapEff:\t0+\nCapBnd:\t0+\nCapAmb:\t0+\nNoNewPrivs:\t1\n")
                mounts = [line.split() for line in run_in(service, "cat", "/proc/1/mounts").splitlines()]
                writable = {kind for _, _, kind, options, *_ in mounts if "rw" in options.split(",")}
                self.assertLessEqual(writable, {"tmpfs", "proc", "devpts", "mqueue"})
                self.assertEqual(run_in(service, "cat", "/sys/fs/cgroup/memory.swap.max"), "0\n")
                self.assertEqual(run_in(service, "python3", "-c", crash), "False\n")

    def test_never_returns_an_incomplete_document_when_memory_runs_out(self):
        """Le moteur annonce alors un enregistrement réussi, mais son fichier est vide ou tronqué."""

        def fill(free):
            """Remplit la mémoire temporaire du moteur, sauf quelques Ko."""
            in_engine(f"head -c {free}k /dev/zero > /tmp/free; cat /dev/zero > /tmp/full; rm /tmp/free")

        def free_and_list():
            """Libère la mémoire temporaire du moteur et renvoie les dossiers qu'il y a laissés."""
            return in_engine("rm /tmp/full; ls -A /tmp")

        self.addCleanup(compose, "up", "--wait", "engine")
        small = "services: {engine: {tmpfs: !override ['/tmp:size=24m', '/run/fonts:uid=10001']}}"
        compose("-f", os.environ["COMPOSE_FILE"], "-f", "-", "up", "--wait", "engine", override=small)
        session = self.session()

        fill(0)
        with self.assertRefused("engine-failure"):
            session.open()
        self.assertEqual(free_and_list(), "")

        for whole, save in (
            (3, lambda: document.text().count("Dupont")),
            (1, lambda: count_pages(document.export())),
        ):
            outcomes = []
            for free in (0, 32, 64, 512, 4096):
                document = session.open()
                document.replace("{{nom}}", "Dupont")
                fill(free)
                try:
                    outcomes.append(save())
                    document.close()
                except Refused as refused:
                    outcomes.append(refused.error["id"])
                self.assertEqual(free_and_list(), "")
            self.assertEqual(set(outcomes), {"engine-failure", whole}, outcomes)
        self.assertNothingSensitiveInLogs()

    def test_never_opens_an_empty_document_when_linux_kills_the_converter(self):
        """Faute de mémoire, Linux peut tuer x2t en pleine écriture. docbuilder ouvre alors ce qu'il en reste."""

        def limit_files(size):
            """Limite la taille des fichiers du moteur. Linux tue x2t dès qu'il la dépasse."""
            in_engine(f"prlimit --pid={processes('python3')} --fsize={size}:")

        # 0,8 Mo, dont x2t fait un fichier de 1,6 Mo.
        template = with_title(*["Bonjour " * 100] * 1000)
        session = self.session()
        self.addCleanup(limit_files, "unlimited")
        limit_files(1_200_000)
        with self.assertRefused("engine-failure"):
            session.open(template)
        self.assertEqual(leftovers(), [])
        limit_files("unlimited")
        self.assertEqual(session.open(template).body().count("Bonjour"), 100_000)

    def test_a_killed_engine_loses_only_its_document(self):
        """Le document répond ensuite comme un document fermé. L'appelant peut en ouvrir un autre aussitôt."""
        session, other = self.session(), self.session()
        lost = session.open()
        skipped = len(read_log("engine"))
        with ThreadPoolExecutor() as pool, suspended("docbuilder") as process:
            replacing = pool.submit(lost.replace, "{{nom}}", "Dupont")
            kept = other.open()
            in_engine(f"kill -KILL {process}")
            with self.assertRefused("engine-failure"):
                replacing.result()
        self.assertEqual([line["error"] for line in read_log("engine", skipped, 1)], ["EngineFailure"])
        with self.assertRefused("engine-failure"):
            session.repeat()
        for operation in (lambda: lost.replace("{{nom}}", "Dupont"), lost.save, lost.export, lost.close):
            with self.assertRefused("unknown-document"):
                operation()
        self.assertEqual(len(leftovers()), 2)
        for document in (kept, session.open()):
            self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 3)
        self.assertNothingSensitiveInLogs()

    def test_recovers_alone_when_the_engine_container_stops(self):
        """Les documents perdus répondent comme des documents fermés."""

        def is_ready():
            try:
                return call("GET", "/v1/health")
            except Refused:
                return False

        session = self.session()
        documents = [session.open() for _ in range(3)]
        # Le conteneur s'arrête parfois avant que Docker ait rendu la réponse de cette commande.
        with contextlib.suppress(subprocess.CalledProcessError):
            in_engine(f"kill -KILL {processes('python3')}")
        wait_until(is_ready)
        for operation in (documents[0].save, documents[1].export, documents[2].close, documents[2].close):
            with self.assertRefused("unknown-document"):
                operation()
        self.assertEqual(session.open().replace("{{nom}}", "Dupont")["count"], 3)
        self.assertEqual(len(leftovers()), 2)

    def test_a_restarted_proxy_closes_every_document_left_open(self):
        """Personne d'autre ne connaît ces documents, dont l'un est même en plein travail."""
        session = Session()
        document, _ = session.open(), session.open()
        with suspended("docbuilder"):
            document.replace("{{nom}}", "Dupont", wait=False)
            compose("restart", "proxy")
            start_service()
            self.assertEqual(leftovers(), [])
        with self.assertRefused("unknown-session"):
            session.give_sign_of_life()

    def test_a_proxy_that_starts_before_its_engine_waits_for_it(self):
        """Quand la machine redémarre, Docker relance les deux conteneurs sans ordre."""
        skipped = len(read_log("proxy"))
        compose("stop", "engine")
        compose("restart", "proxy")
        # Le contrôle de santé du proxy, qui tourne donc déjà.
        failure = read_log("proxy", skipped, 1)[0]
        self.assertEqual((failure["operation"], failure["result"]), ("health", "engine-failure"))
        start_service()

    def test_tells_whether_the_service_is_ready(self):
        self.assertEqual(compose("ps", "--format", "{{.Health}}", "proxy"), "healthy\n")
        self.assertEqual(call("GET", "/v1/health"), {"ready": True, "version": VERSION})
        quitted, session = Session(), self.session()
        quitted.open()
        skipped = len(read_log("proxy"))
        compose("stop", "engine")
        try:
            with self.assertRefused("engine-failure"):
                call("GET", "/v1/health")
            failure = read_log("proxy", skipped, 1)[0]
            self.assertEqual((failure["operation"], failure["result"]), ("health", "engine-failure"))
            quitted.quit()
            with self.assertRefused("engine-failure"):
                session.open()
        finally:
            compose("up", "--wait", "engine")
        self.assertEqual(call("GET", "/v1/health"), {"ready": True, "version": VERSION})
        # Le moteur est revenu, mais la demande garde la réponse qu'elle a déjà reçue.
        with self.assertRefused("engine-failure"):
            session.repeat()
        self.assertEqual(session.open().replace("{{nom}}", "Dupont")["count"], 3)

    def test_logs_its_version_when_it_starts(self):
        """Le journal du proxy annonce son démarrage et sa version, hors des lignes d'opération."""
        lines = [json.loads(line) for line in compose("logs", "--no-log-prefix", "proxy").splitlines()]
        starts = [line for line in lines if line.get("event") == "start"]
        self.assertTrue(starts)
        self.assertEqual(starts[0]["version"], VERSION)

    def test_quickly_tells_that_the_engine_no_longer_answers(self):
        """Bien avant la durée maximale d'une opération, une minute."""
        with suspended("python3"):
            started = time.monotonic()
            with self.assertRefused("engine-failure"):
                call("GET", "/v1/health")
            self.assertLess(time.monotonic() - started, 10)

    def test_waits_for_an_engine_that_starts_slowly(self):
        """Le socket du moteur précédent existe encore : il ne doit pas faire passer le nouveau pour prêt."""
        self.addCleanup(compose, "up", "--wait", "engine")
        slow = "services: {engine: {cpus: 0.2}}"
        compose("-f", os.environ["COMPOSE_FILE"], "-f", "-", "up", "--wait", "engine", override=slow)
        self.assertEqual(call("GET", "/v1/health"), {"ready": True, "version": VERSION})

    def test_does_not_start_without_a_chosen_engine_or_without_a_token(self):
        for setting, advice in (
            ("COMUTATOR_ENGINE", "COMUTATOR_ENGINE=onlyoffice ou COMUTATOR_ENGINE=euro-office"),
            ("COMUTATOR_TOKEN", "créer un jeton dans le fichier .env, voir README.md"),
        ):
            with self.subTest(setting):
                settings = {name: value for name, value in os.environ.items() if name != setting}
                command = ["docker", "compose", "up", "--detach"]
                start = subprocess.run(command, env=settings, capture_output=True, text=True)
                self.assertNotEqual(start.returncode, 0)
                self.assertIn(advice, start.stderr)

    def test_refuses_to_start_with_a_bad_setting(self):
        """Le message dit quoi corriger, sans citer la valeur, car celle du jeton est secrète."""

        def start(service, name, value, _):
            command = ["docker", "compose", "run", "--rm", "--no-deps", "-T", "--env", f"{name}={value}", service]
            return subprocess.run(command, capture_output=True, text=True, timeout=20)

        token = "compter au moins 32 caractères, sans espace ni accent"
        number = "être un nombre entier de 1 à 999999"
        cases = [
            ("proxy", "COMUTATOR_TOKEN", "", token),
            ("proxy", "COMUTATOR_TOKEN", "x" * 31, token),
            ("proxy", "COMUTATOR_TOKEN", "x" * 32 + " ", token),
            ("proxy", "COMUTATOR_TOKEN", "é" * 32, token),
            ("proxy", "COMUTATOR_MAX_SIZE_MB", "0", number),
            ("proxy", "COMUTATOR_MAX_SIZE_MB", "50 Mo", number),
            ("proxy", "COMUTATOR_MAX_OPERATION_SECONDS", "-1", number),
            ("proxy", "COMUTATOR_MAX_SILENCE_SECONDS", "1000000", number),
            ("engine", "COMUTATOR_MAX_DOCUMENTS", "0", number),
            ("engine", "COMUTATOR_MAX_UNPACKED_SIZE_MB", "0.5", number),
        ]
        with ThreadPoolExecutor(4) as pool:
            failures = list(pool.map(start, *zip(*cases, strict=True)))
        for (_, name, value, advice), failure in zip(cases, failures, strict=True):
            with self.subTest(name, value=value):
                self.assertEqual(failure.returncode, 1)
                self.assertIn(f"{name} doit {advice} : voir README.md.", failure.stderr)
                self.assertNotRegex(failure.stderr, "Traceback|x{31}|é{32}")


class OldFormatTest(ServiceTest):
    """Les modèles dans l'ancien format de Word, des `.doc` qu'écrit tests/old_doc.py."""

    def test_fills_and_renders_a_template(self):
        body = (
            "Convention de {{nom}}\r\x01\rNom\x07Ville\x07\x07{{nom}}\x07{{ville}}\x07\x07"
            'Voir \x13 HYPERLINK "https://example.org/" \x14le site\x15 de {{ville}}\r'
        )
        template = old_doc(body, header="Dossier {{nom}}", pictures=[KEPT["PNG"]], state=0x8C)
        session = self.session()
        for method in ("Open", "Add"):
            with self.subTest(method):
                document = session.open(template, method=method)
                self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 2)
                self.assertEqual(document.replace("{{ville}}", "Lyon")["count"], 2)
                filled = "Convention de Dupont\r\rNom\rVille\rDupont\rLyon\rVoir le site de Lyon"
                self.assertEqual(document.body(), filled)
                self.assertIn("Dossier {{nom}}", document.text())
                with zipfile.ZipFile(io.BytesIO(document.save())) as saved:
                    pictures = [saved.read(name) for name in saved.namelist() if name.startswith("word/media/")]
                self.assertEqual(pictures, [KEPT["PNG"]])
                self.assertEqual(count_pages(document.export()), 1)

    def test_says_whether_the_original_is_in_the_old_format(self):
        """L'adaptateur COM doit le savoir : il n'écrit jamais par-dessus un tel fichier."""
        session = self.session()
        for original, is_old in ((old_doc("Bonjour {{nom}}\r"), True), (TEMPLATE, False)):
            for method in ("Open", "Add"):
                with self.subTest(method, is_old=is_old):
                    answer = session.send(f"{session.path}/documents?method={method}", original)
                    self.assertIs(answer["old_format"], is_old)

    def test_goes_through_the_checks_of_a_docx(self):
        """À l'ouverture, puis avant un PDF."""
        session = self.session()
        with self.assertRefused("not-compared", "un champ que Word met à jour à l'ouverture, comme SAVEDATE"):
            session.open(old_doc("Le \x13 SAVEDATE \x1412 mars 2024\x15\r"), method="Add")
        document = session.open(old_doc("Le \x13 DATE \x1412 mars 2024\x15\r"), method="Add")
        self.assertEqual(document.body(), "Le 12 mars 2024")
        with self.assertRefused("not-compared", f"PDF d'un modèle qui contient {RECALCULATED}, comme DATE"):
            document.export()

    def test_refuses_what_the_conversion_loses(self):
        """Le moteur le perd sans le dire."""
        session, drawing = self.session(), "une image ou un autre dessin"
        for lost, template in (
            ("du texte", old_doc("Fin de {{nom}} sans marque de paragraphe")),
            ("du texte et une cellule de tableau", old_doc("Trois\x07cellules\x07{{nom}}\x07\x07Fin\r", columns=2)),
            (drawing, old_doc("\x01\r", pictures=[b""])),
            # Une zone de dessin, que Word met dans un champ verrouillé.
            (drawing, old_doc("\x13 SHAPE \x14\x01\x15\r", pictures=[b""], state=0x9C)),
            ("un trait d'union insécable", old_doc("Celui\x1eci\r")),
            ("un trait d'union conditionnel", old_doc("Celui\x1fci\r")),
        ):
            reason = f"la conversion du modèle en DOCX perdrait {lost}."
            for method in ("Open", "Add"):
                with self.subTest(lost, method=method), self.assertRefused("not-compared", reason):
                    session.open(template, method=method)
        self.assertEqual(leftovers(), [])

    def test_refuses_what_the_converted_document_would_not_show(self):
        session, text = self.session(), "Bonjour {{nom}}, le \x13 DATE \x141er mars 2020\x15.\r"
        for template, reason in (
            (old_doc(text, storages=["Macros"]), "contient des macros"),
            (old_doc(text, flags=0x100), "est protégé par un mot de passe"),
            # Un mot de passe pour modifier le document, et non pour l'ouvrir.
            (old_doc(text, flags=0x800), "est protégé par un mot de passe"),
            (old_doc(text, flags=1), "est un modèle de l'ancien format, un .dot"),
            (old_doc(text, settings=0x8000), "contient le suivi des modifications activé"),
            (old_doc(text, settings=0x2000000), "contient une protection contre les modifications"),
            (old_doc(text, tables={54: bytes(16)}), "contient un sous-document"),
            (old_doc(text, tables={138: bytes(16)}), "contient un balisage XML personnalisé"),
            (old_doc(text, tables={166: bytes(16)}), "contient un déplacement suivi"),
            (old_doc(text, state=0x90), "contient un champ verrouillé"),
            (
                old_doc("Dossier \x13 docproperty Dossier \x1412\x15\r"),
                "contient un champ DOCPROPERTY, dont la conversion perdrait la propriété",
            ),
            (old_doc(text, modifier=0x1AB), "contient des mises en forme d'un enregistrement rapide"),
            (old_doc("Nom\x07Dupont\x06Lyon\x06\x06\x07\x07Fin\r"), "contient un tableau dans un tableau"),
            (old_doc(text).replace(b"\xec\xa5\xc1\0", b"\xdc\xa5\x65\0"), "est dans un format d'avant Word 97"),
            (b"\xdb\xa5\x2d\0" + bytes(1000), "est dans un format d'avant Word 97"),
            (rb"{\rtf1\ansi Bonjour {{nom}}.\par}", "est au format RTF"),
            (b"<html><body><p>Bonjour {{nom}}.</p></body></html>", "est une page HTML ou un fichier XML"),
        ):
            with self.subTest(reason), self.assertRefused("not-compared", f"le modèle {reason}."):
                session.open(template, method="Add")

    def test_refuses_a_damaged_or_hostile_file_and_goes_on(self):
        session = self.session()
        other = session.open()
        # Au-delà de 7 Mo, la place des secteurs demande elle-même des secteurs. Il y en a deux ici.
        large = old_doc("Bonjour {{nom}}\r", tables={92: bytes(16_000_000)})
        self.assertEqual(session.open(large, method="Add").replace("{{nom}}", "Dupont")["count"], 1)
        first = 512 * (struct.unpack_from("<I", large, 68)[0] + 1)
        looping = large[: first + 508] + large[68:72] + large[first + 512 :]
        # Un dernier secteur de 4 octets : son propre numéro, sans aucune place.
        number = struct.pack("<I", len(large) // 512 - 1)
        endless = large[:68] + number + large[72:] + number
        damaged_files = damaged_docs(old_doc("Bonjour {{nom}}\r")) | {
            "places qui tournent en rond": looping,
            "places qui ne finissent jamais": endless,
        }
        for damage, template in damaged_files.items():
            with self.subTest(damage), self.assertRefused("corrupted-template"):
                session.open(template, method="Add")
        self.assertEqual(other.replace("{{nom}}", "Dupont")["count"], 3)
        self.assertNothingSensitiveInLogs()


class PdfFontsTest(ServiceTest):
    """Les polices d'un PDF. Un script lancé après le moteur montre aux tests le PDF qu'il écrit, ou le remplace."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        folder = Path(cls.enterClassContext(tempfile.TemporaryDirectory()))
        folder.chmod(0o755)
        converter, program = folder / "x2t", "/opt/engine/server/FileConverter/bin/x2t"
        converter.write_text(f'#!/bin/sh\n{program}.bin "$@"\nsh /dev/shm/then\ntrue\n')
        converter.chmod(0o755)
        mount = {"type": "bind", "source": str(converter), "target": program, "read_only": True}
        changed = json.dumps({"services": {"engine": {"volumes": [mount]}}})
        cls.addClassCleanup(compose, "up", "--wait", "engine")
        compose("-f", os.environ["COMPOSE_FILE"], "-f", "-", "up", "--wait", "engine", override=changed)

    def after_each_conversion(self, script):
        """Fait lancer ce script de sh chaque fois que le moteur a écrit un fichier, avant que le service le lise."""
        in_engine(f"cat > /dev/shm/then << 'END'\n{script}\nEND")

    def engine_file(self, *command, **options):
        """Lance dans le conteneur du moteur une commande qui lit ou écrit un PDF."""
        command = ["docker", "compose", "exec", "-T", "engine", *command]
        return subprocess.run(command, capture_output=True, check=True, **options).stdout

    def test_corrects_their_number_of_characters_and_nothing_else(self):
        """Les pages, les mots et leur place sont donc ceux que donne le moteur."""
        self.after_each_conversion("cp /tmp/*/output.pdf /dev/shm/engine.pdf")
        for name, template in {
            "une page": TEMPLATE,
            "plus de 64 Ko": with_title(*["Bonjour " * 100] * 300),
            "des symboles": with_body(TEMPLATE, f"<w:p>{symbol('Wingdings', 'F0FC')}{symbol('Symbol', 'F0B7')}</w:p>"),
        }.items():
            with self.subTest(name):
                pdf = self.session().open(template).export()
                engine_pdf = self.engine_file("cat", "/dev/shm/engine.pdf")
                with self.assertRaisesRegex(AssertionError, "annonce 256 caractères"):
                    check_fonts(engine_pdf)
                ours, theirs = without_sizes(pdf), without_sizes(engine_pdf)
                self.assertEqual([number for number in ours | theirs if ours.get(number) != theirs.get(number)], [])

    def test_the_examples_for_windows_are_the_pdfs_of_today(self):
        """tests/test_com.py les fait dessiner et imprimer par Windows, où les moteurs ne tournent pas."""
        self.after_each_conversion("true")
        engine = os.environ["COMUTATOR_ENGINE"]
        examples = {engine: TEMPLATE} | ({"cinq-pages": with_five_pages()} if engine == "onlyoffice" else {})
        for name, template in examples.items():
            example = FIXTURES / "pdf" / f"{name}.pdf"
            latest = ROOT / "artifacts" / "pdf" / example.name
            latest.parent.mkdir(parents=True, exist_ok=True)
            latest.write_bytes(self.session().open(template).export())
            advice = f"si le changement est voulu, regarder {latest}, puis le copier dans fixtures/pdf/"
            with self.subTest(name):
                self.assertEqual(without_dates(latest.read_bytes()), without_dates(example.read_bytes()), advice)

    def test_returns_a_right_pdf_as_it_is(self):
        """Il en sera ainsi le jour où les moteurs seront corrigés."""
        self.after_each_conversion("true")
        pdf = self.session().open().export()
        self.engine_file("cp", "/dev/stdin", "/dev/shm/right.pdf", input=pdf)
        self.after_each_conversion("cp /dev/shm/right.pdf /tmp/*/output.pdf")
        self.assertEqual(self.session().open(with_title("Autre titre")).export(), pdf)

    def test_saves_but_does_not_print_a_pdf_whose_fonts_it_cannot_correct(self):
        change_file, change_description = "s|/Length1 |/Length9 |", "s|/FontDescriptor|/FontDescriptoR|"
        for change in (change_file, f"{change_file}; {change_description}"):
            self.after_each_conversion(f"sed -i '{change}' /tmp/*/output.pdf\ncp /tmp/*/output.pdf /dev/shm/engine.pdf")
            with self.subTest(change):
                skipped = len(read_log("engine"))
                document = self.session().open()
                self.assertEqual(document.export(), self.engine_file("cat", "/dev/shm/engine.pdf"))
                with self.assertRefused("not-compared", "Windows remplacerait une police du PDF"):
                    document.print()
                for line in read_log("engine", skipped, 2):
                    self.assertRegex(line["at"][-1], r"/pdf_fonts\.py:\d+$")
        self.assertNothingSensitiveInLogs()


class LimitsTest(ServiceTest):
    """Le service, avec des limites basses pour les atteindre vite."""

    settings = {
        "COMUTATOR_MAX_DOCUMENTS": "2",
        "COMUTATOR_MAX_SIZE_MB": "1",
        "COMUTATOR_MAX_UNPACKED_SIZE_MB": "5",
        "COMUTATOR_ENGINE_MEMORY": "3g",
    }

    def test_the_memory_of_the_engine_is_limited_without_swap(self):
        limits = run_in("engine", "cat", "/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory.swap.max")
        self.assertEqual(limits, f"{3 * 2**30}\n0\n")

    def test_refuses_one_document_too_many_until_there_is_room(self):
        """La limite compte les documents de toutes les sessions, même en cours d'ouverture."""

        def open_one(session):
            try:
                return session.open()
            except Refused as refused:
                return refused.error["id"]

        sessions = [self.session() for _ in range(6)]
        with ThreadPoolExecutor() as pool:
            outcomes = list(pool.map(open_one, sessions))
        self.assertEqual(outcomes.count("too-many-documents"), 4, outcomes)
        document = next(outcome for outcome in outcomes if isinstance(outcome, Document))
        first, second = self.session(), Session()

        with self.assertRefused("too-many-documents", "COMUTATOR_MAX_DOCUMENTS"):
            first.open()
        document.close()
        with self.assertRefused("corrupted-template"):
            first.open(b"Bonjour")
        second.open()
        with self.assertRefused("too-many-documents"):
            first.open()
        second.quit()
        first.open()

    def test_refuses_a_template_that_is_too_big(self):
        session = self.session()
        with self.assertRefused("corrupted-template"):
            session.open(bytes(2**20))
        with self.assertRefused("document-too-large", "COMUTATOR_MAX_SIZE_MB"):
            session.open(bytes(2**20 + 1))
        with self.assertRefused("document-too-large"):
            session.repeat()
        with self.assertRefused("document-too-large"):
            call("PUT", session.path, bytes(2**20 + 1))
        for _ in range(5):
            # Cet appelant ne lit la réponse qu'après avoir tout envoyé.
            with self.assertRefused("document-too-large"):
                session.open(bytes(30_000_000))
        session.open()

    def test_refuses_a_template_that_is_too_big_once_unpacked(self):
        """L'archive n'est pas crue sur parole : elle peut annoncer une taille fausse."""
        session = self.session()
        with zipfile.ZipFile(io.BytesIO(TEMPLATE)) as archive:
            # Chaque partie compte pour 4 Ko de plus, y compris celle qui est ajoutée.
            room = 5 * 2**20 - sum(part.file_size + 4096 for part in archive.infolist()) - 4096
        for case, template in {
            "une partie": with_zeros(TEMPLATE, room + 1),
            "deux parties": with_zeros(TEMPLATE, room // 2, room // 2),
            "parties vides": with_zeros(TEMPLATE, *[0] * 5 * 2**8),
            "taille cachée": with_zeros(TEMPLATE, 2 * room, announced=10, summed=10),
        }.items():
            with self.subTest(case), self.assertRefused("document-too-large", "COMUTATOR_MAX_UNPACKED_SIZE_MB"):
                session.open(template)
        for case, template in {
            "taille fausse": with_zeros(TEMPLATE, 1000, announced=10),
            "compression hors du format": with_zeros(TEMPLATE, 1000, compression=zipfile.ZIP_BZIP2),
        }.items():
            with self.subTest(case), self.assertRefused("corrupted-template"):
                session.open(template)
        # Une fois converti, cet ancien modèle de 0,2 Mo en fait 7.
        with self.assertRefused("document-too-large", "COMUTATOR_MAX_UNPACKED_SIZE_MB"):
            session.open(old_doc("\v" * 200_000 + "\r"), method="Add")
        self.assertEqual(leftovers(), [])
        session.open(with_zeros(TEMPLATE, room))

    def test_a_hostile_old_template_cannot_take_all_the_memory(self):
        """Pour en trouver, Linux arrêterait des programmes du moteur, et d'autres documents avec eux."""
        session = self.session()
        other = session.open()
        bookmarks = bytearray(old_doc("Bonjour {{nom}}\r"))
        # Le convertisseur croit cette taille, celle de la table des signets.
        struct.pack_into("<I", bookmarks, bookmarks.index(b"\xec\xa5\xc1\0") + 154 + 8 * 23 + 4, 2**31 - 1)
        for excess, template, *error in (
            ("signets", bytes(bookmarks), "not-compared", "abîmé, ou trop long pour être converti."),
            ("texte", old_doc("x" * 900_000 + "\r", copies=4700), "corrupted-template"),
        ):
            with self.subTest(excess), self.assertRefused(*error):
                session.open(template, method="Add")
        self.assertIn("\noom_kill 0\n", run_in("engine", "cat", "/sys/fs/cgroup/memory.events"))
        self.assertEqual(other.replace("{{nom}}", "Dupont")["count"], 3)

    def test_stops_the_conversion_of_an_old_template_that_takes_too_much_space(self):
        """Le convertisseur copie une image autant de fois qu'un `.doc` la montre."""
        session = self.session()
        with ThreadPoolExecutor() as pool:
            suspending = pool.submit(suspend_next, "x2t")
            # Le temps que Docker lance cette commande.
            time.sleep(1)
            opening = pool.submit(session.open, old_doc("Bonjour {{nom}}\r"), method="Add")
            suspending.result()
            in_engine("head -c 6000000 /dev/zero > $(ls -d /tmp/*)/image")
            with self.assertRefused("document-too-large", "COMUTATOR_MAX_UNPACKED_SIZE_MB"):
                opening.result()
        self.assertEqual(leftovers(), [])

    def test_invites_to_send_only_a_template_that_it_will_read(self):
        for length, token, status in ((len(TEMPLATE), "", b" 401 "), (2**20 + 1, TOKEN, b" 413 ")):
            with self.subTest(status), Session().announce(length, token) as (_, answer):
                self.assertIn(status, answer)
        with self.session().announce(len(TEMPLATE)) as (connection, answer):
            self.assertIn(b" 100 ", answer)
            connection.send(TEMPLATE)
            self.assertEqual(connection.getresponse().status, 200)


class DeadlineTest(ServiceTest):
    """Le service, avec une durée maximale d'opération assez courte pour l'atteindre."""

    # Moins, et une machine chargée n'aurait pas toujours le temps d'ouvrir un document, ni de lancer x2t.
    limit = 8
    settings = {"COMUTATOR_MAX_OPERATION_SECONDS": str(limit)}

    def test_stops_the_engine_of_an_operation_that_takes_too_long(self):
        operations = {
            "remplacement": lambda document: document.replace("{{nom}}", "Dupont"),
            "DOCX": Document.save,
            "PDF": Document.export,
        }
        documents = [self.session().open() for _ in operations]
        with suspended("docbuilder"), ThreadPoolExecutor() as pool:
            started = time.monotonic()
            stopping = [pool.submit(operation, document) for operation, document in zip(operations.values(), documents)]
            for name, document, stopped in zip(operations, documents, stopping):
                with self.subTest(name):
                    with self.assertRefused("operation-timeout", "COMUTATOR_MAX_OPERATION_SECONDS"):
                        stopped.result()
                    with self.assertRefused("operation-timeout"):
                        document.session.repeat()
                    with self.assertRefused("unknown-document"):
                        document.save()
            self.assertAlmostEqual(time.monotonic() - started, self.limit, delta=2)
            wait_until(lambda: leftovers() == [])

    def assertStopsNextEngine(self, operation, program="docbuilder"):
        """Suspend le moteur que lance cette opération, et vérifie qu'il n'en reste rien ensuite."""
        with ThreadPoolExecutor() as pool:
            suspending = pool.submit(suspend_next, program)
            # Le temps que Docker lance cette commande.
            time.sleep(1)
            with self.assertRefused("operation-timeout"):
                operation()
            suspending.result()
        wait_until(lambda: leftovers() == [])

    def test_stops_an_opening_that_takes_too_long(self):
        """Le document n'a pas encore d'identifiant pour l'appelant, mais son moteur tourne déjà."""
        self.assertStopsNextEngine(self.session().open)

    def test_stops_the_conversion_of_an_old_template_that_takes_too_long(self):
        """Une seule tourne à la fois : celle-ci ne doit pas bloquer les suivantes."""
        session, template = self.session(), old_doc("Bonjour {{nom}}\r")

        def convert():
            return session.open(template, method="Add")

        def converts():
            # La première conversion menée à bien est lente : sur une machine chargée, elle dépasse aussi la limite.
            with contextlib.suppress(Refused):
                return convert()

        self.assertStopsNextEngine(convert, "x2t")
        wait_until(converts)

    def test_also_stops_the_engine_that_reads_the_groups_of_a_document(self):
        """Oublié, ce second moteur garderait pour lui la mémoire d'un autre document."""
        self.assertStopsNextEngine(self.session().open(GROUPED).export)

    def test_the_limit_covers_the_whole_operation(self):
        """Un PDF demande deux ordres au moteur, ici plus courts que la limite. Le second lance x2t."""
        document = self.session().open()
        with ThreadPoolExecutor() as pool, suspended("docbuilder") as process:
            suspending = pool.submit(suspend_next, "x2t")
            started = time.monotonic()
            exporting = pool.submit(document.export)
            time.sleep(2.5)
            in_engine(f"kill -CONT {process}")
            with self.assertRefused("operation-timeout"):
                exporting.result()
            self.assertAlmostEqual(time.monotonic() - started, self.limit, delta=2)
            suspending.result()

    def test_leaves_nothing_open_when_the_engine_answers_too_late(self):
        """Suspendu, l'adaptateur moteur garde les ordres du proxy, et les exécute tous ensemble à son réveil."""

        def refusal(operation):
            try:
                operation()
            except Refused as refused:
                return refused.error["id"]

        session, *others = [self.session() for _ in range(10)]
        document = session.open()
        operations = [document.save, *[other.open for other in others]]
        skipped = len(read_log("engine"))
        with suspended("python3"):
            with ThreadPoolExecutor(len(operations)) as pool:
                self.assertEqual({*pool.map(refusal, operations)}, {"operation-timeout"})
            with self.assertRefused("unknown-document"):
                document.save()
        self.assertEqual(session.open().replace("{{nom}}", "Dupont")["count"], 3)
        wait_until(lambda: len(leftovers()) == 2)
        self.assertEqual(read_log("engine", skipped), [])

    def test_the_limit_covers_all_the_documents_of_a_session_that_quits(self):
        """Même si l'adaptateur moteur ne répond plus, chaque document est fermé à son réveil."""
        session = Session()
        for _ in range(5):
            session.open()
        with suspended("python3"):
            started = time.monotonic()
            session.quit()
            # Le proxy attend une seconde de plus que le moteur s'arrête.
            self.assertAlmostEqual(time.monotonic() - started, self.limit + 1, delta=2)
        wait_until(lambda: leftovers() == [])


class SilenceTest(ServiceTest):
    """Le service, avec un délai de silence assez court pour l'attendre."""

    settings = {"COMUTATOR_MAX_SILENCE_SECONDS": "3"}

    def test_only_a_silent_session_is_removed_with_its_documents(self):
        """Toute demande compte comme un signe de vie, même refusée. Le délai ne court pas pendant une demande."""

        def open_slowly(session):
            with session.announce(len(TEMPLATE)) as (connection, _):
                for start, end in ((0, 100), (100, 200), (200, None)):
                    time.sleep(1.5)
                    connection.send(TEMPLATE[start:end])
                return connection.getresponse().status

        def only_the_silent_document_is_closed():
            """Donne d'abord un signe de vie de chaque sorte."""
            alive.give_sign_of_life()
            call("PUT", created_again.path, {"application": "word"})
            with self.assertRefused("unexpected-number"):
                refused.repeat(number=9)
            return opening.done() and len(leftovers()) == 2 * 4

        # Chaque session est créée juste avant de servir, car une machine chargée ouvre lentement un document.
        skipped = len(read_log("proxy"))
        silent = Session()
        document = silent.open()
        quitted = Session()
        quitted.open()
        quitted.quit()
        busy = Session()
        slow_document = busy.open()
        with ThreadPoolExecutor() as pool, suspended("docbuilder"):
            saving = pool.submit(slow_document.save)
            created_again, refused = Session(), Session()
            created_again.open()
            refused.open()
            alive, sending = Session(), Session()
            opening = pool.submit(open_slowly, sending)
            wait_until(only_the_silent_document_is_closed)
        self.assertEqual(opening.result(), 200)
        self.assertTrue(saving.result().startswith(b"PK"))
        for session in (busy, sending, alive, created_again, refused):
            session.quit()
        for request in (
            silent.repeat,
            silent.open,
            document.save,
            silent.give_sign_of_life,
            silent.quit,
            quitted.repeat,
        ):
            with self.assertRefused("unknown-session"):
                request()

        lines = read_log("proxy", skipped)
        expired = [line for line in lines if line["operation"] == "expire"]
        self.assertEqual([(line["session"], line["result"]) for line in expired], [(lines[0]["session"], "ok")])
        self.assertEqual([line["result"] for line in lines if line["operation"] == "alive"], ["unknown-session"])
        self.assertNothingSensitiveInLogs()

    def test_a_silent_connection_is_closed(self):
        """Un poste éteint ne la ferme pas lui-même."""
        host, port = PROXY.split(":")
        with (
            socket.create_connection((host, int(port)), timeout=20) as silent,
            socket.create_connection((host, int(port)), timeout=20) as unfinished,
        ):
            unfinished.sendall(b"GET /v1/health HTTP/1.1\r\n")
            for connection in (silent, unfinished):
                self.assertEqual(connection.recv(1), b"")


if __name__ == "__main__":
    unittest.main()
