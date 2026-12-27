"""Teste le contrôle des documents : il accepte des documents conformes, et refuse ceux abîmés ou décalés exprès.

Usage : python3 tests/test_check_documents.py
"""

import csv
import json
import sys
import tempfile
import unittest
from pathlib import Path

import check_documents
import compare_replay
import compare_to_word
from damaged_docx import corrupted_bytes, damaged

TEMPLATE = (check_documents.FIXTURES / "template.docx").read_bytes()
BODY, STYLES, TYPES = "word/document.xml", "word/styles.xml", "[Content_Types].xml"
ROOT_RELATIONS, BODY_RELATIONS = "_rels/.rels", "word/_rels/document.xml.rels"
A4_HEIGHT = 842
# Le nom vient en dernier : c'est lui que les essais déplacent.
WORDS = (("Patient : Marie Dupont", 71, 133), ("Nom", 71, 233), ("Dupont", 296, 233))
DIFFERENT_WORDS = "les mots, leur ordre ou leur page ne sont pas ceux de la référence"
DIFFERENT_PAGES = "le nombre ou la taille des pages n'est pas celui de la référence"
READING = {"text": "Patient : Marie Dupont\r", "pages": 1, "tables": 1, "pictures": 0, "messages": []}
OTHER_READINGS = {
    "Word ne l'ouvre pas : 0x800A1401": {"error": "0x800A1401"},
    "Word affiche un message en l'ouvrant : Microsoft Word": {"messages": ["Microsoft Word"]},
    "Word y lit un autre texte que dans la référence": {"text": "Patient : Marie Durand\r"},
    "pages comptées par Word : 2 au lieu de 1": {"pages": 2},
    "tableaux comptés par Word : 0 au lieu de 1": {"tables": 0},
    "images comptées par Word : 1 au lieu de 0": {"pictures": 1},
}


def filled(row):
    """Remplit le modèle sans moteur ni Word."""
    return damaged(TEMPLATE, BODY, lambda part: check_documents.fill(part.decode(), row).encode())


def pdf(*pages, height=A4_HEIGHT):
    """Écrit un PDF. Chaque page est une liste de textes, avec leur place en points : (texte, gauche, ligne de base).

    Les places partent du coin en haut à gauche de la page.
    """
    objects = [
        "<</Type/Catalog/Pages 2 0 R>>",
        f"<</Type/Pages/Count {len(pages)}/Kids[{' '.join(f'{4 + 2 * i} 0 R' for i in range(len(pages)))}]>>",
        "<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>",
    ]
    for number, page in enumerate(pages):
        shown = "\n".join(f"BT /F 11 Tf {left} {height - base} Td ({text}) Tj ET" for text, left, base in page)
        objects += [
            f"<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 {height}]/Resources<</Font<</F 3 0 R>>>>"
            f"/Contents {5 + 2 * number} 0 R>>",
            f"<</Length {len(shown)}>>\nstream\n{shown}\nendstream",
        ]
    content, offsets = "%PDF-1.4\n", []
    for number, one in enumerate(objects, 1):
        offsets.append(len(content))
        content += f"{number} 0 obj\n{one}\nendobj\n"
    table = "".join(f"{offset:010} 00000 n \n" for offset in offsets)
    size = len(objects) + 1
    return (
        f"{content}xref\n0 {size}\n0000000000 65535 f \n{table}"
        f"trailer\n<</Size {size}/Root 1 0 R>>\nstartxref\n{len(content)}\n%%EOF"
    ).encode("latin-1")


def moved(right=0, down=0):
    """Déplace le dernier mot, de ce nombre de points."""
    text, left, base = WORDS[-1]
    return (*WORDS[:-1], (text, left + right, base + down))


def read_patients(path):
    with open(path, encoding="utf-8", newline="") as file:
        return list(csv.DictReader(file))


def write_documents(folder, patients):
    """Remplit le modèle pour chaque patient, comme le ferait une application cliente."""
    for row in patients:
        (folder / f"{row['nom']}_{row['prenom']}.docx").write_bytes(filled(row))


class FolderTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)


class DocxTest(FolderTest):
    def setUp(self):
        super().setUp()
        write_documents(self.folder, read_patients(check_documents.PATIENTS))
        self.path = self.folder / "Dupont_Marie.docx"
        self.docx = self.path.read_bytes()

    def defects(self):
        """Donne les défauts du seul document changé. Les autres doivent rester conformes."""
        defects = check_documents.check(self.folder, with_pdf=False)
        self.assertEqual({name for name, found in defects.items() if found} - {self.path.name}, set())
        return defects[self.path.name]

    def test_accepts_filled_templates(self):
        self.assertEqual(self.defects(), [])

    def test_refuses_a_part_that_cannot_be_read(self):
        for case, content in {
            "corps tronqué": damaged(self.docx, BODY, lambda part: part[: len(part) // 2]),
            "octets abîmés": self.docx.replace(*corrupted_bytes(self.docx)),
            "archive tronquée": self.docx[: len(self.docx) // 2],
        }.items():
            with self.subTest(case):
                self.path.write_bytes(content)
                self.assertRegex(" ".join(self.defects()), "^illisible : ")

    def test_refuses_an_absent_part(self):
        self.path.write_bytes(damaged(self.docx, STYLES))
        self.assertEqual(self.defects(), ["word/styles.xml : partie absente"])

    def test_refuses_a_part_that_no_relation_reaches(self):
        for relations, part in {ROOT_RELATIONS: BODY, BODY_RELATIONS: STYLES}.items():
            with self.subTest(relations):
                self.path.write_bytes(damaged(self.docx, relations))
                self.assertEqual(self.defects(), [f"{part} : aucune relation n'y mène"])

    def test_refuses_a_part_without_a_declared_type(self):
        self.path.write_bytes(damaged(self.docx, TYPES, lambda part: part.replace(b'"rels"', b'"autre"')))
        self.assertEqual(self.defects(), [f"{part} : sans type déclaré" for part in (ROOT_RELATIONS, BODY_RELATIONS)])

    def test_refuses_the_use_of_an_absent_relation(self):
        self.path.write_bytes(damaged(self.docx, BODY, lambda part: part.replace(b"<w:r>", b'<w:r r:id="rId99">', 1)))
        self.assertEqual(self.defects(), ["word/document.xml : la relation rId99 n'existe pas"])


class ApplicationTest(FolderTest):
    """Contrôle les documents d'une application cliente contre ses seuls patients, alors que d'autres travaillaient."""

    def setUp(self):
        super().setUp()
        own, others, *_ = check_documents.FOUR
        self.output = self.folder / own.stem
        self.output.mkdir()
        self.own, self.others = read_patients(own), read_patients(others)

    def defects(self):
        return check_documents.check_application(self.output, with_pdf=False)

    def test_accepts_the_documents_of_its_patients(self):
        write_documents(self.output, self.own)
        self.assertEqual(list(self.defects().values()), [[], [], []])

    def test_refuses_the_documents_of_another_application(self):
        write_documents(self.output, self.others)
        self.assertEqual(sorted(self.defects().values()), [["absent"]] * 3 + [["jamais demandé"]] * 3)

    def test_refuses_a_value_of_another_application(self):
        phone = self.others[0]["telephone"]
        write_documents(self.output, [self.own[0] | {"telephone": phone}, *self.own[1:]])
        ((defect,),) = [found for found in self.defects().values() if found]
        self.assertIn(phone, defect)

    def test_no_value_belongs_to_two_applications(self):
        """Sinon, un échange entre elles pourrait passer inaperçu."""
        values = [
            {value for row in read_patients(path) for value in row.values()}
            for path in (check_documents.PATIENTS, *check_documents.APPLICATIONS.glob("*.csv"))
        ]
        self.assertEqual(len(values), 7)
        self.assertEqual(len(set().union(*values)), sum(map(len, values)))


@unittest.skipUnless(sys.platform == "darwin", "Les PDF se lisent avec un outil de macOS.")
class ComparisonTest(FolderTest):
    """Compare à la référence un DOCX et un PDF d'un moteur. Au départ, ils lui sont conformes."""

    DOCX, PDF, REFERENCE = "serie-1/Dupont_Marie.docx", "serie-1/Dupont_Marie.pdf", "reference/Dupont_Marie.docx"

    def setUp(self):
        super().setUp()
        self.reference, self.output = self.folder / "reference", self.folder / "onlyoffice"
        for folder in (self.reference, self.output / "serie-1", self.output / "word" / "serie-1"):
            folder.mkdir(parents=True)
            (folder / "Dupont_Marie.docx").touch()
            (folder / "Dupont_Marie.pdf").write_bytes(pdf(WORDS))
        self.readings = dict.fromkeys((self.REFERENCE, self.DOCX), READING)

    def defects(self):
        with open(self.output / "word" / "lectures.jsonl", "w", encoding="utf-8") as file:
            file.writelines(json.dumps({"document": name} | one) + "\n" for name, one in self.readings.items())
        compared = compare_to_word.compare(self.output, self.reference, with_docx=True)
        self.assertEqual(set(compared), {self.DOCX, self.PDF})
        return {name: found for name, (found, _) in compared.items() if found}

    def test_accepts_the_same_documents(self):
        self.assertEqual(self.defects(), {})
        (self.output / self.PDF).write_bytes(pdf(moved(right=0.8, down=0.8)))
        self.assertEqual(self.defects(), {})

    def test_refuses_a_word_moved_on_purpose(self):
        # Le PDF du moteur, puis celui que Word tire de son DOCX.
        for name, path in {self.PDF: self.PDF, self.DOCX: f"word/{self.PDF}"}.items():
            for move in ({"right": 1.5}, {"right": -1.5}, {"down": 1.5}, {"down": -1.5}):
                with self.subTest(name, **move):
                    (self.output / path).write_bytes(pdf(moved(**move)))
                    self.assertEqual(self.defects(), {name: ["un mot est à 1,5 pt de sa place dans la référence"]})
            (self.output / path).write_bytes(pdf(WORDS))

    def test_refuses_another_text_and_other_pages(self):
        for case, (content, defect) in {
            "autre mot": (pdf((*WORDS[:-1], ("Martin", 296, 233))), DIFFERENT_WORDS),
            "mot absent": (pdf(WORDS[:-1]), DIFFERENT_WORDS),
            "mot sur une autre page": (pdf(WORDS[:-1], WORDS[-1:]), DIFFERENT_WORDS),
            "page sans texte en plus": (pdf(WORDS, ()), DIFFERENT_PAGES),
            "page moins haute": (pdf(WORDS, height=792), DIFFERENT_PAGES),
        }.items():
            with self.subTest(case):
                (self.output / self.PDF).write_bytes(content)
                self.assertEqual(self.defects(), {self.PDF: [defect]})

    def test_refuses_a_pdf_that_cannot_be_read(self):
        (self.output / self.PDF).write_bytes(b"pas un PDF")
        (self.output / "word" / self.PDF).unlink()
        self.assertEqual(self.defects(), dict.fromkeys((self.PDF, self.DOCX), ["PDF absent ou illisible"]))

    def test_refuses_a_docx_that_word_reads_otherwise(self):
        for defect, change in OTHER_READINGS.items():
            with self.subTest(defect):
                self.readings[self.DOCX] = READING | change
                self.assertEqual(self.defects(), {self.DOCX: [defect]})
        del self.readings[self.DOCX]
        self.assertEqual(self.defects(), {self.DOCX: ["Word ne l'a pas lu"]})

    def test_accepts_nothing_without_a_reference(self):
        self.readings[self.REFERENCE] = {"error": "0x800A1401"}
        self.assertEqual(self.defects(), {self.DOCX: ["Word n'a pas lu le document de la référence"]})
        del self.readings[self.REFERENCE]
        self.assertEqual(self.defects(), {self.DOCX: ["Word n'a pas lu le document de la référence"]})

        self.readings[self.REFERENCE] = READING
        without_pdf = dict.fromkeys((self.PDF, self.DOCX), ["PDF de la référence absent ou illisible"])
        (self.reference / "Dupont_Marie.pdf").write_bytes(b"pas un PDF")
        self.assertEqual(self.defects(), without_pdf)
        (self.reference / "Dupont_Marie.pdf").unlink()
        self.assertEqual(self.defects(), without_pdf)


@unittest.skipUnless(sys.platform == "darwin", "Les PDF se lisent avec un outil de macOS.")
class ReplayTest(FolderTest):
    """Compare à la référence les modèles remplis par un moteur avec les appels de Teamworks."""

    def setUp(self):
        super().setUp()
        self.reference, self.output = self.folder / "word", self.folder / "onlyoffice"
        for folder in (self.reference, self.output):
            folder.mkdir()
            for name in ("lettre", "fiche"):
                (folder / f"{name}.pdf").write_bytes(pdf(WORDS))
            self.write_readings(folder, READING)

    def write_readings(self, folder, reading):
        """Change ce que Word a lu dans la lettre. La fiche reste la même des deux côtés."""
        with open(folder / "lectures.jsonl", "w", encoding="utf-8") as file:
            for name, one in {"lettre.doc": reading, "fiche.doc": READING}.items():
                if one:
                    print(json.dumps({"document": name} | one), file=file)

    def compare(self):
        """Lance la comparaison. Donne les défauts, puis la ligne de la lettre dans le relevé."""
        defects = compare_replay.compare(self.output, self.reference, ("lettre.doc", "fiche.doc"))
        report = (self.output / "releve.md").read_text(encoding="utf-8").splitlines()
        self.assertIn("| fiche.doc | 1 | 1 | 0 | 6 | 0 | 0,0 | non |", report)
        return defects, next(line for line in report if line.startswith("| lettre.doc |"))

    def test_accepts_the_same_documents(self):
        self.assertEqual(self.compare(), ([], "| lettre.doc | 1 | 1 | 0 | 6 | 0 | 0,0 | non |"))

    def test_notes_the_pages_of_the_pdf(self):
        # Word n'annonce qu'une page pour certains documents dont il tire pourtant un PDF de deux pages.
        for folder in (self.reference, self.output):
            (folder / "lettre.pdf").write_bytes(pdf(WORDS, ()))
        self.assertEqual(self.compare(), ([], "| lettre.doc | 2 | 1 | 0 | 6 | 0 | 0,0 | non |"))

    def test_only_notes_the_words_that_moved(self):
        (self.output / "lettre.pdf").write_bytes(pdf(moved(right=148.1)))
        self.assertEqual(self.compare(), ([], "| lettre.doc | 1 | 1 | 0 | 6 | 1 | 148,1 | non |"))

    def test_only_notes_the_loss_of_the_last_empty_line(self):
        self.write_readings(self.reference, READING | {"text": READING["text"] + "\r"})
        self.assertEqual(self.compare(), ([], "| lettre.doc | 1 | 1 | 0 | 6 | 0 | 0,0 | oui |"))

    def test_refuses_another_empty_line(self):
        different = ["lettre.doc : Word y lit un autre texte que dans la référence"]
        for case, text, reference in (
            ("ligne vide en trop", "Nom\r\r", "Nom\r"),
            ("deux lignes vides perdues", "Nom\r", "Nom\r\r\r"),
            ("ligne vide perdue au milieu", "Nom\rDupont\r", "Nom\r\rDupont\r"),
        ):
            with self.subTest(case):
                self.write_readings(self.output, READING | {"text": text})
                self.write_readings(self.reference, READING | {"text": reference})
                self.assertEqual(self.compare()[0], different)

    def test_refuses_a_document_that_word_reads_otherwise(self):
        for defect, change in OTHER_READINGS.items():
            with self.subTest(defect):
                self.write_readings(self.output, READING | change)
                self.assertEqual(self.compare()[0], [f"lettre.doc : {defect}"])

    def test_refuses_another_word_or_another_page(self):
        for defect, pages in {
            DIFFERENT_WORDS: [(*WORDS[:-1], ("Martin", 296, 233))],
            DIFFERENT_PAGES: [WORDS, ()],
        }.items():
            with self.subTest(defect):
                (self.output / "lettre.pdf").write_bytes(pdf(*pages))
                self.assertEqual(self.compare()[0], [f"lettre.doc : {defect}"])

    def test_refuses_a_missing_document(self):
        self.write_readings(self.output, None)
        self.assertEqual(self.compare()[0], ["lettre.doc : Word ne l'a pas lu"])

    def test_refuses_an_incomplete_reference(self):
        # Word a pu s'arrêter avant d'avoir lu tous ses documents.
        self.write_readings(self.reference, None)
        self.assertEqual(self.compare()[0], ["lettre.doc : Word n'a pas lu le document de la référence"])


if __name__ == "__main__":
    unittest.main()
