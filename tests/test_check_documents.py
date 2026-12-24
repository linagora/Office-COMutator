"""Teste le contrôle des documents : il accepte des documents conformes, et refuse ceux abîmés exprès.

Usage : python3 tests/test_check_documents.py
"""

import csv
import tempfile
import unittest
from pathlib import Path

import check_documents
from damaged_docx import corrupted_bytes, damaged

TEMPLATE = (check_documents.FIXTURES / "template.docx").read_bytes()
BODY, STYLES, TYPES = "word/document.xml", "word/styles.xml", "[Content_Types].xml"
ROOT_RELATIONS, BODY_RELATIONS = "_rels/.rels", "word/_rels/document.xml.rels"


def filled(row):
    """Remplit le modèle sans moteur ni Word."""
    return damaged(TEMPLATE, BODY, lambda part: check_documents.fill(part.decode(), row).encode())


class FolderTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)


class DocxTest(FolderTest):
    def setUp(self):
        super().setUp()
        with open(check_documents.FIXTURES / "patients.csv", encoding="utf-8", newline="") as file:
            for row in csv.DictReader(file):
                (self.folder / f"{row['nom']}_{row['prenom']}.docx").write_bytes(filled(row))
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


if __name__ == "__main__":
    unittest.main()
