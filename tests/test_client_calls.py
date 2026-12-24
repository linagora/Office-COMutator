"""Teste ce que la qualification tire des appels d'applications clientes qui travaillent à la fois.

Usage : python3 tests/test_client_calls.py
"""

import json
import tempfile
import unittest
from pathlib import Path

from client_calls import Call, calls_at_once, open_at_first_quit, read_calls, working_seconds


def application(start, *open_seconds):
    """Les appels d'une application cliente : un document après l'autre, chacun ouvert pendant ce nombre de secondes.

    Il se passe une seconde entre deux documents.
    """
    calls, now = [Call("Dispatch", start, start + 1)], start + 2
    for seconds in open_seconds:
        calls += [Call("Open", now, now + 1), Call("SaveAs2", now + 1, now + seconds)]
        now += seconds
        calls.append(Call("Close", now, now + 0.5))
        now += 1
    return [*calls, Call("Quit", now, now + 0.5)]


class ClientCallsTest(unittest.TestCase):
    def test_reads_the_calls_of_an_application(self):
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(read_calls(Path(folder)), [])
            line = {"member": "Open", "start": 12.5, "seconds": 0.25}
            Path(folder, "durees.jsonl").write_text(json.dumps(line) + "\n", encoding="utf-8")
            self.assertEqual(read_calls(Path(folder)), [("Open", 12.5, 12.75)])

    def test_times_the_work_of_an_application(self):
        # Son objet `Application` obtenu, elle attend encore une seconde avant d'ouvrir son document.
        self.assertEqual(working_seconds(application(0, 4)), 5.5)
        self.assertEqual(working_seconds([Call("Dispatch", 0, 1)]), 0)

    def test_counts_the_calls_in_progress_at_once(self):
        # Demander l'objet `Application` ne fait encore travailler aucun moteur.
        created = Call("Dispatch", 0, 1)
        for case, expected, applications in (
            ("aucune application", 0, []),
            ("l'une après l'autre", 1, [application(0, 4), application(100, 4)]),
            ("deux à la fois", 2, [application(0, 4), application(0.5, 4), application(100, 4)]),
            ("trois à la fois", 3, [application(0, 4), application(0.5, 4), application(0.7, 4)]),
            ("l'une commence quand l'autre finit", 1, [[Call("Open", 0, 1)], [Call("Open", 1, 2)]]),
            ("à tour de rôle", 1, [[created, Call("Open", 1, 2)], [created, Call("Open", 2, 3)]]),
        ):
            with self.subTest(case):
                self.assertEqual(calls_at_once(applications), expected)

    def test_counts_the_documents_open_when_a_first_application_quits(self):
        first = application(0, 5)
        for case, expected, others in (
            ("seule", 0, []),
            ("une autre a un document ouvert", 1, [application(0, 20)]),
            ("une autre ouvre le sien", 1, [application(5.5, 20)]),
            ("une autre est entre deux documents", 0, [application(0, 5.5, 20)]),
            ("une autre n'a pas commencé", 0, [application(100, 5)]),
            ("deux autres travaillent", 2, [application(0, 20), application(0, 2, 20)]),
        ):
            with self.subTest(case):
                self.assertEqual(open_at_first_quit([first, *others]), expected)

    def test_counts_no_document_when_no_application_quits(self):
        self.assertEqual(open_at_first_quit([[Call("Open", 0, 1)]]), 0)


if __name__ == "__main__":
    unittest.main()
