"""Tests du moteur. Ils s'exécutent dans le conteneur : voir scripts/phase0.sh."""

import sys
import tempfile
import unittest
from pathlib import Path

sys.path[:0] = ["/opt/adapter", "/tests"]

from docbuilder_engine import EngineError, render
from docx_text import texts

FIXTURES = Path("/fixtures")


class EngineTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.output = self.folder / "sortie.docx"

    def render(self, replacements, template="template.docx"):
        return render(FIXTURES / template, self.output, replacements)

    def output_text(self):
        return "\n".join(line for lines in texts(self.output).values() for line in lines)

    def test_counts_occurrences_and_accepts_a_missing_field(self):
        self.assertEqual(self.render([("{{nom}}", "Dupont"), ("{{absent}}", "x")]), [3, 0])
        self.assertEqual(self.output_text().count("Dupont"), 3)

    def test_replacements_apply_in_order(self):
        self.assertEqual(self.render([("{{nom}}", "{{prenom}}"), ("{{prenom}}", "Marie")]), [3, 6])

    def test_empty_value_removes_the_field(self):
        self.render([("{{nom}}", "")])
        self.assertNotIn("{{nom}}", self.output_text())

    def test_values_are_never_interpreted(self):
        hostile = 'É"\'\\ <b>&amp; $& \U0001f600 "}]; Api.Inexistant(); //\nbuilder.CloseFile();'
        self.assertEqual(self.render([("{{nom}}", hostile)]), [3])
        self.assertEqual(self.output_text().count(hostile), 3)

    def test_replaces_in_every_zone_of_the_document(self):
        self.assertEqual(self.render([("{{nom}}", "Dupont")], "template-limites.docx"), [10])
        text = self.output_text()
        for case in ("SIMPLE", "RUNS", "TABLEAU-IMBRIQUE", "CONTROLE", "REVISION", "ZONE-TEXTE", "NOTE", "ENTETE", "PIED"):
            with self.subTest(case):
                self.assertIn(f"CAS-{case} Dupont", text)
        for unchanged in ("CAS-CASSE {{NOM}}", "CAS-COUPE {{nom}}", "CAS-SUPPRESSION  fin"):
            self.assertIn(unchanged, text)

    def test_missing_template(self):
        with self.assertRaisesRegex(EngineError, "introuvable"):
            self.render([], "absent.docx")

    def test_corrupted_template_fails_without_output_nor_leak(self):
        template = self.folder / "corrompu.docx"
        template.write_bytes(b"pas un zip")
        with self.assertRaises(EngineError) as caught:
            render(template, self.output, [("{{nom}}", "VALEUR-SENSIBLE")])
        self.assertNotIn("VALEUR-SENSIBLE", str(caught.exception))
        self.assertFalse(self.output.exists())

    def test_leaves_no_temporary_file(self):
        self.render([("{{nom}}", "Dupont")])
        self.assertEqual(list(Path(tempfile.gettempdir()).glob("comutator-*")), [])


if __name__ == "__main__":
    unittest.main()
