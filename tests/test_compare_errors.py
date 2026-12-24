"""Teste la comparaison à Word des erreurs rejouées : toute réponse différente est signalée.

Usage : python3 tests/test_compare_errors.py
"""

import unittest

from compare_errors import NO_SERVICE, NOT_FOUND, find_problems, table

ABSENT, LOCKED = "Open, nom sans extension", "SaveAs2, format 12, nom d'un fichier verrouillé"
STOPPED = "une fois Word arrêté, Document.SaveAs2"


def error(question, scode, seconds=0.02):
    return {"case": question, "hresult": "0x80020009", "scode": scode, "seconds": seconds}


def lost(question, seconds):
    return {"case": question, "hresult": "0x800706BA", "scode": None, "seconds": seconds}


# Ce que Word a répondu dans la VM, sauf à la dernière question, qu'il n'a pas reçue.
SAME = [
    error(ABSENT, "0x800A1436"),
    {"case": NOT_FOUND, "result": False, "seconds": 0.01},
    error(LOCKED, "0x800A14E9"),
    lost(STOPPED, 31.5),
    lost(NO_SERVICE, 30.42),
]


class CompareErrorsTest(unittest.TestCase):
    def test_accepts_the_answers_of_word(self):
        self.assertEqual(list(find_problems(SAME)), [])

    def test_reports_any_other_answer(self):
        for answer, problem in (
            (error(ABSENT, "0x800A1066"), "0x80020009, 0x800A1066 au lieu de 0x80020009, 0x800A1436"),
            ({"case": ABSENT, "result": True, "seconds": 0.02}, "True au lieu de 0x80020009, 0x800A1436"),
            ({"case": NOT_FOUND, "result": True, "seconds": 0.01}, "True au lieu de False"),
            (error(NOT_FOUND, "0x80004005"), "0x80020009, 0x80004005 au lieu de False"),
            ({"case": LOCKED, "result": None, "seconds": 0.1}, "None au lieu de 0x80020009, 0x800A14E9"),
            (error(STOPPED, "0x80004005"), "0x80020009, 0x80004005 au lieu de 0x800706BA"),
            ({"case": STOPPED, "python": "AttributeError", "seconds": 0}, "AttributeError au lieu de 0x800706BA"),
            ({**lost(NO_SERVICE, 30.42), "hresult": "0x80040154"}, "0x80040154 au lieu de 0x800706BA"),
        ):
            with self.subTest(problem):
                self.assertEqual(list(find_problems([*SAME, answer])), [f"{answer['case']} : {problem}"])

    def test_reports_a_question_that_word_never_had(self):
        self.assertEqual(
            list(find_problems([error("Open, nom inconnu", "0x800A1436")])),
            ["Open, nom inconnu : 0x80020009, 0x800A1436 au lieu de ?"],
        )

    def test_reports_a_new_application_refused_too_soon_or_too_late(self):
        for seconds, problems in {29.9: 1, 30: 0, 59.9: 0, 60: 1}.items():
            with self.subTest(seconds=seconds):
                self.assertEqual(len(list(find_problems([lost(NO_SERVICE, seconds)]))), problems)

    def test_shows_each_question_once_beside_the_answer_of_word(self):
        again = {"case": NOT_FOUND, "result": True, "seconds": 0.034}
        lines = list(table([*SAME, again]))
        self.assertEqual(len(lines), 2 + len(SAME))
        self.assertIn(f"| {ABSENT} | 0x80020009, 0x800A1436 | 0x80020009, 0x800A1436 | 1 | 0,02 |", lines)
        self.assertIn(f"| {NOT_FOUND} | False | False ou True | 2 | 0,03 |", lines)
        self.assertIn(f"| {NO_SERVICE} | 0x800706BA | 0x800706BA | 1 | 30,42 |", lines)


if __name__ == "__main__":
    unittest.main()
