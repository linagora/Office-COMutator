"""Relève dans Word les erreurs et les comportements que la substitution devra reproduire.

Usage : python probe_word.py DOSSIER_DES_MODELES DOSSIER_DE_SORTIE
Écrit une ligne JSON par cas, et limites.docx pour connaître la portée de Content.Find.
"""

import json
import sys
from pathlib import Path

import pythoncom
import win32com.client
import win32con
import win32file

DOCX = 12
PDF = 17
FIND_STOP = 0
REPLACE_ALL = 2


def code(value):
    return None if value is None else f"0x{value & 0xFFFFFFFF:08X}"


def report(case, action):
    try:
        outcome = {"result": action()}
    except pythoncom.com_error as error:
        _, source, message, _, _, scode = error.excepinfo or (None,) * 6
        outcome = {"hresult": code(error.hresult), "scode": code(scode), "source": source, "message": message}
    except AttributeError as error:
        outcome = {"python": f"AttributeError: {error}"}
    print(json.dumps({"case": case, **outcome}, ensure_ascii=False), flush=True)


def replace(document, text, value, match_case=True):
    options = (match_case, False, False, False, False, True, FIND_STOP, False)
    return document.Content.Find.Execute(text, *options, value, REPLACE_ALL)


def main(fixtures, output):
    fixtures, output = Path(fixtures).resolve(), Path(output).resolve()
    template, corrupted, locked = str(fixtures / "template.docx"), output / "corrompu.docx", output / "verrouille.docx"
    word = win32com.client.Dispatch("Word.Application")
    word.DisplayAlerts = 0

    def replaced_text(value, initial="[{{nom}}]", find="{{nom}}", match_case=True):
        document = word.Documents.Add()
        try:
            document.Content.Text = initial
            replace(document, find, value, match_case)
            return document.Content.Text
        finally:
            document.Close(0)

    try:
        limits = word.Documents.Open(str(fixtures / "template-limites.docx"), False, True)
        report("repère présent", lambda: replace(limits, "{{nom}}", "Dupont"))
        report("repère absent", lambda: replace(limits, "{{absent}}", "x"))
        report("enregistrement", lambda: limits.SaveAs2(str(output / "limites.docx"), DOCX))
        report("fichier existant", lambda: limits.SaveAs2(str(output / "limites.docx"), DOCX))
        report("dossier absent", lambda: limits.SaveAs2(str(output / "absent" / "x.docx"), DOCX))
        handle = win32file.CreateFile(str(locked), win32con.GENERIC_WRITE, 0, None, win32con.CREATE_ALWAYS, 0, None)
        report("fichier verrouillé", lambda: limits.SaveAs2(str(locked), DOCX))
        report("fichier verrouillé, export PDF", lambda: limits.ExportAsFixedFormat(str(locked), PDF))
        handle.Close()
        report("dossier absent, export PDF", lambda: limits.ExportAsFixedFormat(str(output / "absent" / "x.pdf"), PDF))
        report("nom du document avant SaveAs2 en PDF", lambda: limits.Name)
        report("SaveAs2 en PDF", lambda: limits.SaveAs2(str(output / "limites-saveas2.pdf"), PDF))
        report("nom du document après SaveAs2 en PDF", lambda: limits.Name)
        report("format d'enregistrement inconnu", lambda: limits.SaveAs2(str(output / "x.abc"), 9999))
        report("format d'export inconnu", lambda: limits.ExportAsFixedFormat(str(output / "x.abc"), 9999))
        limits.Close(0)
        report("document fermé", lambda: limits.Name)
        report("membre inconnu", lambda: word.Inexistant)
        report("modèle absent", lambda: word.Documents.Open(str(fixtures / "absent.docx")).Name)
        for case, value in {
            "valeur vide": "",
            "valeur avec ^p": "a^pb",
            "valeur avec ^&": "a^&b",
            "valeur avec ^^": "a^^b",
            "valeur avec \\n": "a\nb",
            "valeur avec \\r": "a\rb",
            "valeur avec \\r\\n": "a\r\nb",
            "valeur avec tabulation": "a\tb",
            "valeur avec saut de ligne de Word": "a\vb",
            "valeur avec apostrophe": "D'Angelo",
            "valeur avec guillemets et balises": "É\"\\ <b>&amp; $&",
        }.items():
            report(case, lambda: replaced_text(value))
        report("casse ignorée, repère", lambda: replaced_text("Dupont", "{{nom}} {{Nom}} {{NOM}}", match_case=False))
        report("casse ignorée, mot", lambda: replaced_text("dupont", "nom Nom NOM", "nom", match_case=False))
        report("valeur de 255 caractères", lambda: len(replaced_text("x" * 255)))
        report("valeur de 256 caractères", lambda: len(replaced_text("x" * 256)))
        corrupted.write_bytes(b"pas un zip")
        report("modèle corrompu", lambda: word.Documents.Open(str(corrupted)).Name)
    finally:
        word.Quit(0)
    report("après Quit", lambda: word.Version)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
