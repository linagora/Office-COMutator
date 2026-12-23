"""Relève dans Word les erreurs et les comportements que la substitution devra reproduire.

Usage : python probe_word.py DOSSIER_DES_MODELES DOSSIER_DE_SORTIE
Écrit une ligne JSON par cas, ainsi que :
- limites.docx, pour connaître la portée de Content.Find ;
- emplacements-N.docx, un par valeur, et emplacements.jsonl, à relire avec word_layout.py ;
- ressemblances.json, les caractères que Word trouve quand il en cherche un autre ;
- suivi.docx, rempli avec le suivi des modifications actif.
"""

import json
import sys
from pathlib import Path

import pythoncom
import win32com.client
import win32con
import win32file
from damaged_docx import damaged_templates
from unsupported_docx import unsupported_templates
from word_layout import VALUES as LAYOUT_VALUES
from word_layout import describe

DOCX = 12
PDF = 17
FIND_STOP = 0
REPLACE_ALL = 2
COLLAPSE_END = 0

VALUES = {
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
    "valeur avec guillemets et balises": 'É"\\ <b>&amp; $&',
    **{f"valeur avec {value}": f"a{value}b" for value in ("^t", "^l", "^s", "^x", "^13", "^0233", "^ ")},
    "valeur qui finit par ^": "a^",
}
LENGTHS = {
    "255 caractères": "x" * 255,
    "256 caractères": "x" * 256,
    "127 émojis et une lettre": "\U0001f600" * 127 + "x",
    "128 émojis": "\U0001f600" * 128,
    "127 ^p et une lettre": "^p" * 127 + "x",
    "128 ^p": "^p" * 128,
}
SYMBOLS = "{[(<«“‘}])>»”’#$%@_*&\"'-+=/\\|~.,;:!?§°€"
# Texte cherché, et texte du document qui lui ressemble.
LOOKALIKES = {
    "apostrophe droite, puis typographique": ("{{l'âge}}", "{{l’âge}}"),
    "apostrophe typographique, puis droite": ("{{l’âge}}", "{{l'âge}}"),
    "guillemets droits, puis typographiques": ('{{"nom"}}', "{{“nom”}}"),
    "guillemets typographiques, puis droits": ("{{“nom”}}", '{{"nom"}}'),
    "guillemets droits, puis français": ('{{"nom"}}', "{{«nom»}}"),
    "espace, puis espace insécable": ("{{nom usuel}}", "{{nom\u00a0usuel}}"),
    "espace insécable, puis espace": ("{{nom\u00a0usuel}}", "{{nom usuel}}"),
    "espace, puis espace fine insécable": ("{{nom usuel}}", "{{nom\u202fusuel}}"),
    "espace, puis deux espaces": ("{{nom usuel}}", "{{nom  usuel}}"),
    "trait d'union, puis trait d'union insécable": ("{{nom-usuel}}", "{{nom\u2011usuel}}"),
    "trait d'union, puis tiret": ("{{nom-usuel}}", "{{nom\u2013usuel}}"),
    "rien, puis trait d'union conditionnel": ("{{nom}}", "{{no\u00adm}}"),
    "rien, puis espace sans chasse": ("{{nom}}", "{{no\u200bm}}"),
    "rien, puis antiliant sans chasse": ("{{nom}}", "{{no\u200cm}}"),
    "rien, puis liant sans chasse": ("{{nom}}", "{{no\u200dm}}"),
    "rien, puis marque de gauche à droite": ("{{nom}}", "{{no\u200em}}"),
    "rien, puis U+FEFF": ("{{nom}}", "{{no\ufeffm}}"),
    "accent composé, puis décomposé": ("{{prénom}}", "{{pre\u0301nom}}"),
    "sans accent, puis avec": ("{{prenom}}", "{{prénom}}"),
    "minuscule accentuée, puis majuscule": ("{{prénom}}", "{{PRÉNOM}}"),
    "minuscule accentuée, puis majuscule sans accent": ("{{prénom}}", "{{PRENOM}}"),
    "ligature, puis deux lettres": ("{{cœur}}", "{{coeur}}"),
    "points de suspension, puis trois points": ("{{nom…}}", "{{nom...}}"),
}
# Le proxy n'accepte dans un texte cherché que des caractères de la première liste. D'autres leur ressemblent.
SEARCHED = [*range(0x20, 0x7F), *range(0xA0, 0x180), *range(0x2010, 0x2028), *range(0x2030, 0x205F), 0x20AC]
SIMILAR = [*range(0x218, 0x21C), *range(0x2000, 0x200B), 0x202F, 0x205F, 0x2212, 0x3000]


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


def found_by(document, character, match_case):
    """Cherche un caractère entre deux « x » et renvoie ceux que Word trouve à cette place."""
    found, area = "", document.Content
    text = f"x{character}x".replace("^", "^^")
    while area.Find.Execute(text, match_case, False, False, False, False, True, FIND_STOP, False):
        found += area.Text[1]
        area.Collapse(COLLAPSE_END)
    return found


def main(fixtures, output):
    fixtures, output = Path(fixtures).resolve(), Path(output).resolve()
    locked = output / "verrouille.docx"
    word = win32com.client.Dispatch("Word.Application")
    word.DisplayAlerts = 0

    def open_document(path):
        return word.Documents.Open(str(path), False, True)

    def replaced_text(value, initial="[{{nom}}]", find="{{nom}}", match_case=True):
        document = word.Documents.Add()
        try:
            document.Content.Text = initial
            replace(document, find, value, match_case)
            return document.Content.Text
        finally:
            document.Close(0)

    try:
        limits = open_document(fixtures / "template-limites.docx")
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

        report("modèle absent", lambda: open_document(fixtures / "absent.docx").Name)
        templates = [(fixtures / name).read_bytes() for name in ("template.docx", "template-limites.docx")]
        for number, (case, content) in enumerate(damaged_templates(*templates).items()):
            path = fixtures / f"abime-{number}.docx"
            path.write_bytes(content)
            report(f"modèle abîmé, {case}", lambda: open_document(path).Content.Text)

        for case, value in VALUES.items():
            report(case, lambda: replaced_text(value))
        for case, value in LENGTHS.items():
            report(f"valeur de {case}", lambda: len(replaced_text(value)))
        report("texte cherché de 256 caractères", lambda: replaced_text("y", f"[{'x' * 256}]", "x" * 256))
        report("casse ignorée, nom", lambda: replaced_text("dupont", "nom Nom NOM", "nom", match_case=False))
        for symbol in SYMBOLS:
            text = f"{symbol}nom {symbol}Nom {symbol}NOM"
            report(
                f"casse ignorée, {symbol}nom", lambda: replaced_text("dupont", text, f"{symbol}nom", match_case=False)
            )
        for case, (find, text) in LOOKALIKES.items():
            for match_case in (True, False):
                name = "casse respectée" if match_case else "casse ignorée"
                report(f"{case}, {name}", lambda: replaced_text("X", text, find, match_case))

        document = word.Documents.Add()
        document.Content.Text = "\r".join(f"x{chr(code)}x" for code in SEARCHED + SIMILAR)
        lookalikes = {
            name: {
                chr(code): found
                for code in SEARCHED
                if (found := found_by(document, chr(code), match_case)) != chr(code)
            }
            for name, match_case in (("casse respectée", True), ("casse ignorée", False))
        }
        with open(output / "ressemblances.json", "w", encoding="utf-8") as file:
            json.dump(lookalikes, file, ensure_ascii=False, indent=2)
        document.Close(0)

        with open(output / "emplacements.jsonl", "w", encoding="utf-8") as answers:
            for number, value in enumerate(LAYOUT_VALUES):
                document = open_document(fixtures / "template-emplacements.docx")
                for place in describe(fixtures / "template-emplacements.docx"):
                    answer = {"place": place, "value": value, "found": replace(document, f"{{{{{place}}}}}", value)}
                    answers.write(json.dumps(answer, ensure_ascii=False) + "\n")
                document.SaveAs2(str(output / f"emplacements-{number}.docx"), DOCX)
                document.Close(0)

        for number, (reason, content) in enumerate(unsupported_templates(templates[0]).items()):
            path = fixtures / f"refus-{number}.docx"
            path.write_bytes(content)
            document = open_document(path)
            for value in ("Dupont", ""):
                report(f"{reason}, {value!r}", lambda: [replace(document, "{{nom}}", value), document.Content.Text])
            document.Close(0)

        document = open_document(fixtures / "template-limites.docx")
        document.TrackRevisions = True
        for value in ("Dupont", "Martin"):
            report(f"suivi actif, {value}", lambda: [replace(document, "{{nom}}", value), document.Content.Text])
        document.SaveAs2(str(output / "suivi.docx"), DOCX)
        document.Close(0)
    finally:
        word.Quit(0)
    report("après Quit", lambda: word.Version)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
