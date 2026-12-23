"""Tests du service par l'API du proxy, avec le vrai moteur. Ils se lancent avec scripts/test.sh."""

import contextlib
import csv
import html
import http.client
import io
import json
import os
import re
import secrets
import socket
import subprocess
import tempfile
import time
import unittest
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from pathlib import Path

import check_documents
from docx_text import W, paragraph_text, parse, texts
from word_layout import LAYOUT, VALUES, describe

FIXTURES = Path(__file__).resolve().parent.parent / "fixtures"
TEMPLATE = (FIXTURES / "template.docx").read_bytes()
HARD_CASES = (FIXTURES / "template-limites.docx").read_bytes()
PLACES = (FIXTURES / "template-emplacements.docx").read_bytes()
LOOKALIKES = Path(__file__).with_name("word_lookalikes.json")

# Valeurs refusées à certains emplacements, faute d'obtenir le même document que Word.
SEVERAL_PARAGRAPHS = {"un^pdeux", "^p", "un^p^pdeux"}
REFUSED_VALUES = {
    place: values
    for places, values in {
        "bord_de_lien, bord_de_controle, controle_verrouille, texte_masque": {*VALUES},
        "liste_deroulante, texte_d_attente, insertion_surlignee": {*VALUES},
        "controle, controle_partiel, controles_imbriques, texte_brut, date, liste_modifiable": SEVERAL_PARAGRAPHS
        | {""},
        "controle_bloc": {""},
        "champ_simple": SEVERAL_PARAGRAPHS | {"a^&b"},
        "mises_en_forme, correcteur, signet, insertion, suppression, insertion_partielle": {"a^&b"},
        "l'apostrophe, une espace, trait-d-union": {"a^&b"},
    }.items()
    for place in places.split(", ")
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
    "corrupted-template": (422, "0x800A1401"),
    "value-too-long": (422, "0x800A16DE"),
    "not-compared": (501, "0x80004001"),
    "engine-failure": (502, "0x80004005"),
}


def compose(*arguments, override=None):
    command = ["docker", "compose", *arguments]
    return subprocess.run(command, input=override, capture_output=True, text=True, check=True).stdout


def run_in(service, *command):
    """Lance une commande dans un conteneur, pour observer ce que l'API ne montre pas."""
    return compose("exec", "-T", service, *command)


PROXY = compose("port", "proxy", "8080").strip()


class Refused(Exception):
    """Une erreur rendue par l'API : son statut HTTP et son contenu."""

    def __init__(self, status, error):
        super().__init__(f"{status} {error}")
        self.status = status
        self.error = error


def call(method, path, content=b"", headers={}, authorization=f"Bearer {TOKEN}"):
    """Envoie une demande au proxy. `content` part tel quel s'il est brut, en JSON sinon."""
    if authorization is not None:
        headers = {**headers, "Authorization": authorization}
    connection = http.client.HTTPConnection(PROXY, timeout=20)
    try:
        connection.request(method, path, content if isinstance(content, bytes) else json.dumps(content), headers)
        response = connection.getresponse()
        answer = response.read()
    finally:
        connection.close()
    if response.getheader("Content-Type") == "application/json":
        answer = json.loads(answer)
    if response.status != 200:
        raise Refused(response.status, answer["error"])
    return answer


def read_log(service, skipped=0, minimum=0):
    """Lignes écrites par un conteneur, sans les premières. Docker les recueille avec un léger retard."""
    for _ in range(50):
        lines = compose("logs", "--no-log-prefix", service).splitlines()[skipped:]
        if len(lines) >= minimum:
            break
        time.sleep(0.1)
    return [json.loads(line) for line in lines]


def send_raw(request):
    """Envoie des octets bruts au proxy. Renvoie le statut, les en-têtes et le contenu de sa réponse."""
    host, port = PROXY.split(":")
    with socket.create_connection((host, int(port)), timeout=20) as connection:
        connection.sendall(request)
        response = http.client.HTTPResponse(connection)
        response.begin()
        return response.status, dict(response.getheaders()), response.read()


def damaged(docx, name, change=lambda content: None):
    """Récrit un DOCX en changeant une partie. Sans changement donné, la partie est retirée."""
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(docx)) as source, zipfile.ZipFile(output, "w") as target:
        for part in source.namelist():
            content = change(source.read(part)) if part == name else source.read(part)
            if content is not None:
                target.writestr(part, content)
    return output.getvalue()


def corrupted_bytes(docx):
    """Quelques octets compressés du corps, et leur version abîmée."""
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        part = archive.getinfo("word/document.xml")
    middle = part.header_offset + 30 + len(part.filename) + part.compress_size // 2
    original = docx[middle : middle + 8]
    return original, bytes(byte ^ 0xFF for byte in original)


def workbook():
    """Un classeur minimal : une archive valide, mais pas un document Word."""
    relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    package = "http://schemas.openxmlformats.org/package/2006"
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w") as target:
        for name, content in {
            "[Content_Types].xml": f'<Types xmlns="{package}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{kind}.sheet.main+xml"/>'
            f'<Override PartName="/xl/sheet1.xml" ContentType="{kind}.worksheet+xml"/></Types>',
            "_rels/.rels": f'<Relationships xmlns="{package}/relationships">'
            f'<Relationship Id="r1" Type="{relations}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
            "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{package}/relationships">'
            f'<Relationship Id="r1" Type="{relations}/worksheet" Target="sheet1.xml"/></Relationships>',
            "xl/workbook.xml": f'<workbook xmlns="{main}" xmlns:r="{relations}">'
            '<sheets><sheet name="A" sheetId="1" r:id="r1"/></sheets></workbook>',
            "xl/sheet1.xml": f'<worksheet xmlns="{main}"><sheetData/></worksheet>',
        }.items():
            target.writestr(name, content)
    return output.getvalue()


def with_title(*texts):
    """Met d'autres textes, un par paragraphe, à la place du titre de template.docx."""
    title = "Compte rendu de consultation"
    xml = html.escape(title.join(texts), quote=False).replace(title, "</w:t></w:r></w:p><w:p><w:r><w:t>")
    return damaged(TEMPLATE, "word/document.xml", lambda part: part.replace(title.encode(), xml.encode()))


class Session:
    """Une session, telle que l'ouvrira l'adaptateur COM."""

    def __init__(self):
        self.path = f"/v1/sessions/{secrets.token_hex(16)}"
        call("PUT", self.path, {"application": "word"})

    def open(self, template=TEMPLATE):
        return Document(f"{self.path}/documents/{call('POST', f'{self.path}/documents', template)['document']}")

    def quit(self, **arguments):
        return call("POST", f"{self.path}/quit", {"SaveChanges": 0, **arguments})


class Document:
    """Un document ouvert dans une session."""

    def __init__(self, path):
        self.path = path

    def replace(self, find, value, **arguments):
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
        return call("POST", f"{self.path}/replace", {**compared, **arguments})

    def save(self, **arguments):
        return call("POST", f"{self.path}/save", {"method": "SaveAs2", "FileFormat": 12, **arguments})

    def text(self):
        """Texte du document enregistré, un paragraphe par ligne, en-têtes, pieds et notes compris."""
        return "\n".join(line for lines in texts(io.BytesIO(self.save())).values() for line in lines)

    def body(self):
        """Corps du document enregistré, avec « \\r » entre deux paragraphes, même vides, comme `Content.Text`."""
        body = parse(io.BytesIO(self.save()))["word/document.xml"]
        return "\r".join(map(paragraph_text, body.iter(W + "p")))

    def close(self, **arguments):
        return call("POST", f"{self.path}/close", {"SaveChanges": 0, **arguments})


class ApiTest(unittest.TestCase):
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

    def assertNothingSensitiveInLogs(self, words=("Dupont",)):
        """Ni valeur, ni repère, ni identifiant, ni jeton."""
        self.assertNotRegex(compose("logs"), "|".join([*words, "{{", "[0-9a-f]{32}"]))

    def test_fills_the_template_for_each_patient(self):
        with open(FIXTURES / "patients.csv", encoding="utf-8", newline="") as file:
            patients = list(csv.DictReader(file))
        with tempfile.TemporaryDirectory() as folder:
            session = Session()
            for patient in patients:
                document = session.open()
                for name, value in patient.items():
                    document.replace("{{%s}}" % name, value)
                content = document.save()
                with zipfile.ZipFile(io.BytesIO(content)) as docx:
                    self.assertIn(PRODUCER, docx.read("docProps/app.xml"))
                Path(folder, f"{patient['nom']}_{patient['prenom']}.docx").write_bytes(content)
                document.close()
            session.quit()
            check_documents.main(folder, with_pdf=False)

    def test_counts_occurrences_and_accepts_a_missing_placeholder(self):
        document = self.session().open()
        self.assertEqual(document.replace("{{nom}}", "Dupont"), {"found": True, "count": 3})
        self.assertEqual(document.replace("{{absent}}", "x"), {"found": False, "count": 0})
        self.assertEqual(document.text().count("Dupont"), 3)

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
                self.assertEqual(document.text().count(value), 3)
                self.assertEqual(document.replace("{{telephone}}", "06")["count"], 3)

    def test_fills_every_place_like_word(self):
        """Contenu relevé dans Word pour chaque valeur à chaque emplacement : tests/word_layout.jsonl."""
        session, untouched = self.session(), describe(io.BytesIO(PLACES))
        references = [json.loads(line) for line in LAYOUT.read_text(encoding="utf-8").splitlines()]
        self.assertEqual(len(references), len(VALUES) * len(untouched))
        for value in VALUES:
            document, expected = session.open(PLACES), {}
            for reference in references:
                if reference["value"] != value:
                    continue
                place = reference["place"]
                with self.subTest(place, value=value):
                    if value in REFUSED_VALUES.get(place, ()):
                        expected[place] = untouched[place]
                        with self.assertRefused("not-compared"):
                            document.replace("{{%s}}" % place, value)
                    else:
                        expected[place] = reference["content"]
                        self.assertEqual(document.replace("{{%s}}" % place, value)["found"], reference["found"])
            for place, content in describe(io.BytesIO(document.save())).items():
                with self.subTest(place, value=value):
                    self.assertEqual(content, expected[place])
            document.close()

    def test_gives_back_what_it_does_not_replace(self):
        document = self.session().open(PLACES)
        self.assertEqual(describe(io.BytesIO(document.save())), describe(io.BytesIO(PLACES)))

    def test_fills_a_paragraph_whose_link_contains_a_bookmark(self):
        """D'un tel lien, le moteur donne le texte, mais rien à la place du signet."""
        bookmark = '<w:bookmarkStart w:id="7" w:name="a"/><w:r><w:t>lien</w:t></w:r><w:bookmarkEnd w:id="7"/>'
        paragraph = f'<w:p><w:r><w:t>{{{{nom}}}}</w:t></w:r><w:hyperlink w:anchor="a">{bookmark}</w:hyperlink></w:p>'
        end = b"<w:sectPr"
        template = damaged(TEMPLATE, "word/document.xml", lambda part: part.replace(end, paragraph.encode() + end))
        document = self.session().open(template)
        self.assertEqual(document.replace("{{nom}}", "Dupont")["count"], 4)
        self.assertTrue(document.body().endswith("Dupontlien"))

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
        for case, template in {
            "vide": b"",
            "pas un DOCX": b"pas un zip",
            "fichier tronqué": TEMPLATE[: len(TEMPLATE) // 2],
            "types absents": damaged(TEMPLATE, "[Content_Types].xml"),
            "classeur": workbook(),
            "corps absent": damaged(TEMPLATE, "word/document.xml"),
            "corps tronqué": damaged(TEMPLATE, "word/document.xml", lambda part: part[: len(part) // 2]),
            "styles tronqués": damaged(TEMPLATE, "word/styles.xml", lambda part: part[: len(part) // 2]),
            "octets abîmés": TEMPLATE.replace(*corrupted_bytes(TEMPLATE)),
            "en-tête absent": damaged(HARD_CASES, "word/header1.xml"),
            "pied de page absent": damaged(HARD_CASES, "word/footer1.xml"),
            "notes de bas de page absentes": damaged(HARD_CASES, "word/footnotes1.xml"),
            "notes de fin absentes": damaged(
                HARD_CASES, "word/document.xml", lambda part: part.replace(b"footnoteReference", b"endnoteReference")
            ),
            "relations absentes": damaged(HARD_CASES, "word/_rels/document.xml.rels"),
        }.items():
            with self.subTest(case), self.assertRefused("corrupted-template"):
                session.open(template)
        self.assertEqual(session.open().replace("{{nom}}", "Dupont")["count"], 3)
        self.assertNothingSensitiveInLogs()

    def test_a_document_only_works_in_its_session_until_it_is_closed(self):
        session, other = Session(), self.session()
        document = session.open()
        stolen = Document(document.path.replace(session.path, other.path))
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

    def test_a_session_handles_one_request_at_a_time(self):
        document = self.session().open()
        with ThreadPoolExecutor(8) as pool:
            answers = list(pool.map(lambda number: document.replace("{{nom}}", f"<{number}>{{{{nom}}}}"), range(20)))
        self.assertEqual([answer["count"] for answer in answers], [3] * 20)
        applied = re.search(r"Nous avons reçu {{prenom}} (.*){{nom}}", document.text())[1]
        self.assertEqual(sorted(map(int, re.findall(r"<(\d+)>", applied))), list(range(20)))

    def test_refuses_what_was_never_compared_to_word_and_changes_nothing(self):
        session = self.session()
        document = session.open()
        before = document.text()
        for argument, value in (
            ("MatchCase", None),
            ("MatchWholeWord", True),
            ("MatchWildcards", True),
            ("MatchSoundsLike", True),
            ("MatchAllWordForms", True),
            ("Forward", False),
            ("Wrap", 1),
            ("Format", True),
            ("Replace", 1),
            ("Replace", None),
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
        for find in ("nom", "É", " {{nom}}", "{{µ}}", "{{İ}}", "{{ſ}}"):
            with self.subTest("casse ignorée", find=find), self.assertRefused("not-compared", "MatchCase"):
                document.replace(find, "Dupont", MatchCase=False)
        for find, match_case in (
            ("{{nom}}", False),
            ("{{1}}", False),
            ("{{nom usuel}}", True),
            ("{{nom-usuel}}", True),
        ):
            with self.subTest("^&", find=find), self.assertRefused("not-compared", "ReplaceWith"):
                document.replace(find, "^&", MatchCase=match_case)
        for argument, value, operation in (
            ("FileFormat", 17, document.save),
            ("method", "ExportAsFixedFormat", document.save),
            ("SaveChanges", -1, document.close),
            ("SaveChanges", -1, session.quit),
        ):
            with self.subTest(argument, value=value), self.assertRefused("not-compared", argument):
                operation(**{argument: value})
        for path, arguments, argument in (
            (f"{document.path}/replace", {"FindText": "{{nom}}", "ReplaceWith": "Dupont", "Replace": 2}, "MatchCase"),
            (f"{document.path}/close", {}, "SaveChanges"),
            (f"{document.path}/print", {}, "opération"),
        ):
            with self.subTest(path), self.assertRefused("not-compared", argument):
                call("POST", path, arguments)
        self.assertEqual(document.text(), before)

    def test_refuses_a_malformed_request(self):
        session = self.session()
        for method, path, content in (
            ("POST", f"{session.path}/quit", b""),
            ("POST", f"{session.path}/quit", b"{"),
            ("POST", f"{session.path}/quit", b"[]"),
            ("POST", f"{session.path}/quit", b"\xff"),
            ("POST", f"{session.path}/quit", b"[" * 100_000),
            ("PUT", "/v1/sessions/identifiant-trop-court", b'{"application": "word"}'),
        ):
            with self.subTest(path, content=content[:9]), self.assertRefused("invalid-request"):
                call(method, path, content)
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
        self.assertEqual((status, set(headers), json.loads(content)), (200, common, {"ready": True}))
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
        document.replace("{{absent}}", "Martin")
        docx = document.save()
        with self.assertRefused("not-compared"):
            document.replace("{{prenom}}", "Marie", Wrap=1)
        with self.assertRefused("not-compared"):
            call("POST", f"{document.path}/Durand", {"Durand": "Durand"})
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
        with self.assertRefused("unknown-session"):
            session.open()
        other.quit()
        elapsed = time.monotonic() - started

        keys = ("operation", "session", "document", "bytes", "count", "result")
        expected = [
            ("create", 1, None, None, None, "ok"),
            ("create", 1, None, None, None, "ok"),
            ("create", 2, None, None, None, "ok"),
            ("open", 1, 1, len(TEMPLATE), None, "ok"),
            ("open", 1, 2, len(HARD_CASES), None, "ok"),
            ("replace", 1, 1, None, 3, "ok"),
            ("replace", 1, 1, None, 0, "ok"),
            ("save", 1, 1, len(docx), None, "ok"),
            ("replace", 1, 1, None, None, "not-compared"),
            (None, None, None, None, None, "not-compared"),
            ("open", 1, None, len(b"Bonjour"), None, "corrupted-template"),
            ("create", None, None, None, None, "invalid-request"),
            (None, None, None, None, None, "unauthorized"),
            ("close", 1, 1, None, None, "ok"),
            ("save", 1, None, None, None, "unknown-document"),
            ("quit", 1, None, None, None, "ok"),
            ("open", None, None, len(TEMPLATE), None, "unknown-session"),
            ("quit", 2, None, None, None, "ok"),
        ]
        lines = read_log("proxy", skipped, len(expected))
        times = [datetime.fromisoformat(line.pop("time")) for line in lines]
        self.assertEqual(times, sorted(times))
        self.assertEqual({moment.utcoffset() for moment in times}, {timedelta(0)})
        durations = [line.pop("seconds") for line in lines]
        self.assertGreater(durations[3], 0, "ouverture du document")
        self.assertLess(sum(durations), elapsed)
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
                b"POST /Dupont HTTP/1.1\r\nContent-Length: 9\r\n\r\n",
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

    def test_closing_leaves_no_file_and_no_process(self):
        def leftovers():
            """Dossiers temporaires et processus du moteur, dans son conteneur."""
            command = "ls -A /tmp; cat /proc/[0-9]*/comm | grep -E 'docbuilder|x2t' || true"
            return run_in("engine", "sh", "-c", command).split()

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
            command = f"head -c {free}k /dev/zero > /tmp/free; cat /dev/zero > /tmp/full; rm /tmp/free"
            run_in("engine", "sh", "-c", command)

        def leftovers():
            return run_in("engine", "sh", "-c", "rm /tmp/full; ls -A /tmp")

        small = "services: {engine: {tmpfs: !override [/tmp:size=24m]}}"
        compose("-f", os.environ["COMPOSE_FILE"], "-f", "-", "up", "--wait", "engine", override=small)
        self.addCleanup(compose, "up", "--wait", "engine")
        session = self.session()

        fill(0)
        with self.assertRefused("engine-failure"):
            session.open()
        self.assertEqual(leftovers(), "")

        outcomes = []
        for free in (0, 64, 512, 4096):
            document = session.open()
            document.replace("{{nom}}", "Dupont")
            fill(free)
            try:
                outcomes.append(document.text().count("Dupont"))
                document.close()
            except Refused as refused:
                outcomes.append(refused.error["id"])
            self.assertEqual(leftovers(), "")
        self.assertEqual(set(outcomes), {"engine-failure", 3}, outcomes)
        self.assertNothingSensitiveInLogs()

    def test_tells_whether_the_service_is_ready(self):
        self.assertEqual(compose("ps", "--format", "{{.Health}}", "proxy"), "healthy\n")
        self.assertEqual(call("GET", "/v1/health"), {"ready": True})
        session = Session()
        session.open()
        skipped = len(read_log("proxy"))
        compose("stop", "engine")
        try:
            with self.assertRefused("engine-failure"):
                call("GET", "/v1/health")
            failure = read_log("proxy", skipped, 1)[0]
            self.assertEqual((failure["operation"], failure["result"]), ("health", "engine-failure"))
            session.quit()
        finally:
            compose("start", "engine")
        for _ in range(100):
            with contextlib.suppress(Refused):
                self.assertEqual(call("GET", "/v1/health"), {"ready": True})
                break
            time.sleep(0.1)
        self.assertEqual(self.session().open().replace("{{nom}}", "Dupont")["count"], 3)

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

    def test_the_proxy_refuses_to_start_with_a_weak_token(self):
        for case, token in {"absent": "", "court": "x" * 31, "espace": "x" * 32 + " ", "accent": "é" * 32}.items():
            with self.subTest(case):
                command = ["docker", "compose", "run", "--rm", "--no-deps", "-T", "--env", f"COMUTATOR_TOKEN={token}"]
                start = subprocess.run([*command, "proxy"], capture_output=True, text=True, timeout=20)
                self.assertEqual(start.returncode, 1)
                self.assertIn("COMUTATOR_TOKEN doit compter au moins 32 caractères", start.stderr)
                self.assertNotRegex(start.stderr, "Traceback|x{31}|é{32}")


if __name__ == "__main__":
    unittest.main()
