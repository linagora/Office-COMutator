"""Relève dans Word les erreurs et les comportements que la substitution devra reproduire.

Usage : python probe_word.py DOSSIER_DES_MODELES DOSSIER_DE_SORTIE
Écrit une ligne JSON par cas, ainsi que :
- limites.docx, pour connaître la portée de Content.Find ;
- emplacements-N.docx, un par valeur, et emplacements.jsonl, à relire avec word_layout.py ;
- ressemblances.json, les caractères que Word trouve quand il en cherche un autre ;
- suivi.docx, rempli avec le suivi des modifications actif.
"""

import hashlib
import json
import re
import sys
import tempfile
from pathlib import Path

import pythoncom
import win32com.client
import win32con
import win32file
import winerror
from damaged_docx import damaged_templates
from installed_adapter import refuse_if_named_word
from unsupported_docx import PREFIXES, unsupported_templates, with_every_prefix, with_other_prefix, with_properties
from word_layout import VALUES as LAYOUT_VALUES
from word_layout import describe

DOCX = 12
# Le format par défaut de Word, qui est aussi un DOCX.
DEFAULT_FORMAT = 16
PDF = 17
FIND_STOP = 0
FIND_CONTINUE = 1
REPLACE_NONE = 0
REPLACE_ONE = 1
REPLACE_ALL = 2
COLLAPSE_END = 0
STORY = 6
ENGLISH = 1033

# Valeur qui omet un argument sans perdre les suivants : voir « Piège de pywin32 » dans docs/compatibility-matrix.md.
OMITTED = win32com.client.VARIANT(pythoncom.VT_ERROR, winerror.DISP_E_PARAMNOTFOUND)
# Arguments que l'application cliente donne à `Find.Execute`, dans l'ordre.
EXECUTE = {
    "FindText": "nom",
    "MatchCase": True,
    "MatchWholeWord": False,
    "MatchWildcards": False,
    "MatchSoundsLike": False,
    "MatchAllWordForms": False,
    "Forward": True,
    "Wrap": FIND_STOP,
    "Format": False,
    "ReplaceWith": "X",
    "Replace": REPLACE_ALL,
}
# Autres arguments d'`ExportAsFixedFormat` et leur valeur par défaut, dans l'ordre.
EXPORT = {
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
# Valeurs qui changent le PDF. Sans elles, des empreintes égales ne prouveraient rien.
EXPORT_CHANGES = {"IncludeDocProps": True, "CreateBookmarks": 1, "DocStructureTags": False, "UseISO19005_1": True}
EXPORT_NUMBER = 552
# Dates et identifiants, qui changent à chaque export.
VOLATILE = re.compile(rb"/(?:CreationDate|ModDate)\s*\([^)]*\)|/ID\s*\[[^]]*\]|<xmp:\w+Date>[^<]*|uuid:[0-9A-Fa-f-]+")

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


def execute(find, **arguments):
    """Appelle `Find.Execute` comme l'application cliente, sauf pour les arguments donnés."""
    return find.Execute(*(EXECUTE | arguments).values())


def execute_only(find, **arguments):
    """Appelle `Find.Execute` avec ces seuls arguments. Les autres sont omis."""
    return find.Execute(*(dict.fromkeys(EXECUTE, OMITTED) | arguments).values())


def replace(document, text, value, match_case=True):
    return execute(document.Content.Find, FindText=text, MatchCase=match_case, ReplaceWith=value)


def found_by(document, character, match_case):
    """Cherche un caractère entre deux « x » et renvoie ceux que Word trouve à cette place."""
    found, area = "", document.Content
    text = f"x{character}x".replace("^", "^^")
    while execute(area.Find, FindText=text, MatchCase=match_case, Replace=REPLACE_NONE):
        found += area.Text[1]
        area.Collapse(COLLAPSE_END)
    return found


def export(document, path, **arguments):
    """Exporte en PDF avec les valeurs par défaut, sauf pour les arguments donnés.

    Renvoie une empreinte du fichier, la même pour deux PDF égaux.
    """
    values = (EXPORT | arguments).values()
    # Par son numéro, car pywin32 remplacerait un argument omis par sa valeur par défaut.
    document._oleobj_.Invoke(EXPORT_NUMBER, 0, pythoncom.DISPATCH_METHOD, True, str(path), PDF, *values)
    return hashlib.sha256(VOLATILE.sub(b"", path.read_bytes())).hexdigest()[:16]


def new_find(document):
    return document.Content.Find


def set_find(document):
    """Un `Find` dont l'application cliente a réglé elle-même les propriétés."""
    find = document.Content.Find
    find.Text, find.MatchCase, find.Replacement.Text = "nom", True, "Y"
    return find


def used_find(document):
    """Un `Find` qui a déjà servi, avec `MatchCase=True`."""
    find = document.Content.Find
    execute(find, FindText="absent")
    return find


def paragraph_find(document):
    return document.Paragraphs(2).Range.Find


def bold_find(document):
    """Un `Find` qui ne cherche que du gras, dans un document où seul le deuxième mot l'est."""
    document.Words(2).Font.Bold = True
    find = document.Content.Find
    find.Font.Bold = True
    return find


def with_property(find_in, name, value):
    """Fait régler par l'application cliente une propriété du `Find` que donne `find_in`."""

    def find_with_property(document):
        find = find_in(document)
        setattr(find, name, value)
        return find

    find_with_property.__name__ = f"{find_in.__name__} avec {name}={value!r}"
    return find_with_property


# Pour chaque argument de `Find.Execute`, des valeurs à comparer à son omission, un texte dont chacune donne un autre
# résultat, l'objet qui cherche et les autres arguments.
OMISSIONS = (
    ("FindText", ("", "nom"), "nom nom", new_find, {}),
    ("FindText", ("", "nom"), "nom nom", set_find, {}),
    ("MatchCase", (True, False), "{{nom}} {{Nom}} {{NOM}}", new_find, {"FindText": "{{nom}}"}),
    ("MatchCase", (True, False), "nom Nom NOM", new_find, {"ReplaceWith": "dupont"}),
    ("MatchCase", (True, False), "nom Nom NOM", set_find, {"ReplaceWith": "dupont"}),
    ("MatchCase", (True, False), "nom Nom NOM", used_find, {"ReplaceWith": "dupont"}),
    ("MatchWholeWord", (True, False), "nom prenom", new_find, {}),
    ("MatchWildcards", (True, False), "n?m nam", new_find, {"FindText": "n?m"}),
    ("MatchSoundsLike", (True, False), "there their", new_find, {"FindText": "there"}),
    ("MatchAllWordForms", (True, False), "go went", new_find, {"FindText": "go"}),
    ("Forward", (True, False), "nom nom", new_find, {"Replace": REPLACE_ONE}),
    ("Wrap", (FIND_STOP, FIND_CONTINUE), "nom\rnom\rnom", paragraph_find, {}),
    ("Format", (True, False), "nom nom", bold_find, {}),
    ("ReplaceWith", ("", "X"), "nom nom", new_find, {}),
    ("ReplaceWith", ("", "X"), "nom nom", set_find, {}),
    ("Replace", (REPLACE_NONE, REPLACE_ONE, REPLACE_ALL), "nom nom", new_find, {}),
)
# Des valeurs qu'un objet neuf n'a pas : on voit ainsi si un argument omis les reprend.
OPTIONS = {
    "MatchWholeWord": True,
    "MatchWildcards": True,
    "MatchSoundsLike": True,
    "MatchAllWordForms": True,
    "Forward": False,
    "Wrap": FIND_CONTINUE,
}
OMISSIONS += tuple(
    (argument, values, text, with_property(find_in, argument, OPTIONS[argument]), others)
    for argument, values, text, find_in, others in OMISSIONS
    if argument in OPTIONS
)


def main(fixtures, output):
    refuse_if_named_word()
    fixtures, output = Path(fixtures).resolve(), Path(output).resolve()
    locked = output / "verrouille.docx"
    word = win32com.client.Dispatch("Word.Application")
    for name in ("Visible", "DisplayAlerts"):
        report(f"{name} au démarrage", lambda: getattr(word, name))
    word.DisplayAlerts = 0

    def open_document(path):
        return word.Documents.Open(str(path), False, True)

    def written_files(method, name, file_format):
        """Renvoie le nom des fichiers que Word écrit quand on lui demande celui-ci."""
        with tempfile.TemporaryDirectory() as folder:
            document = word.Documents.Add()
            try:
                getattr(document, method)(str(Path(folder, name)), file_format)
            finally:
                document.Close(0)
            return [path.name for path in Path(folder).iterdir()]

    def replaced_text(value, initial="[{{nom}}]", find="{{nom}}", match_case=True):
        document = word.Documents.Add()
        try:
            document.Content.Text = initial
            replace(document, find, value, match_case)
            return document.Content.Text
        finally:
            document.Close(0)

    def found_and_text(text, find_in, **arguments):
        """Renvoie la réponse de `Find.Execute` dans un document neuf, et le texte obtenu."""
        document = word.Documents.Add()
        try:
            document.Content.Text = text
            # Word ne connaît la prononciation et les formes d'un mot qu'en anglais.
            document.Content.LanguageID = ENGLISH
            return [execute(find_in(document), **arguments), document.Content.Text]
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
        report("fichier verrouillé, SaveAs2 en PDF", lambda: limits.SaveAs2(str(locked), PDF))
        handle.Close()
        report("dossier absent, export PDF", lambda: limits.ExportAsFixedFormat(str(output / "absent" / "x.pdf"), PDF))
        report("dossier absent, SaveAs2 en PDF", lambda: limits.SaveAs2(str(output / "absent" / "x.pdf"), PDF))
        report("nom du document avant SaveAs2 en PDF", lambda: limits.Name)
        report("SaveAs2 en PDF", lambda: limits.SaveAs2(str(output / "limites-saveas2.pdf"), PDF))
        report("nom du document après SaveAs2 en PDF", lambda: limits.Name)
        report("format d'enregistrement inconnu", lambda: limits.SaveAs2(str(output / "x.abc"), 9999))
        report("format d'export inconnu", lambda: limits.ExportAsFixedFormat(str(output / "x.abc"), 9999))
        find = new_find(limits)
        limits.Close(0)
        report("document fermé", lambda: limits.Name)
        report("Find d'un document fermé", lambda: execute(find))
        report("membre inconnu", lambda: word.Inexistant)

        for name in ("nom", "nom.prenom", "nom.docx", "nom.pdf"):
            for method, file_format in (("SaveAs2", DOCX), ("SaveAs2", PDF), ("ExportAsFixedFormat", PDF)):
                case = f"fichier « {name} », {method}, format {file_format}"
                report(case, lambda: written_files(method, name, file_format))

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

        for argument, values, text, find_in, others in OMISSIONS:
            for value in (*values, OMITTED):
                name = "omis" if value is OMITTED else repr(value)
                case = f"{argument} {name}, {find_in.__name__}, {text!r}"
                report(case, lambda: found_and_text(text, find_in, **{**others, argument: value}))
        options = [name for name in EXECUTE if name not in ("FindText", "ReplaceWith", "Replace")]
        for others in ((), ("Replace",), ("ReplaceWith",), ("ReplaceWith", "Replace")):
            for text, find in (("{{nom}} {{Nom}} {{NOM}}", "{{nom}}"), ("nom Nom NOM", "nom")):
                arguments = {"FindText": find, "ReplaceWith": "dupont"} | dict.fromkeys((*options, *others), OMITTED)
                case = f"toutes les options omises, {', '.join(others) or 'sans autre omission'}, {text!r}"
                report(case, lambda: found_and_text(text, new_find, **arguments))

        document = word.Documents.Add()
        find = new_find(document)
        for name in ("Text", *options):
            report(f"propriété {name} d'un Find neuf", lambda: getattr(find, name))
        report("propriété Replacement.Text d'un Find neuf", lambda: find.Replacement.Text)
        area = document.Content
        area.Find.MatchCase = True
        report("MatchCase réglé, relu depuis le même Range", lambda: area.Find.MatchCase)
        report("MatchCase réglé, relu depuis un autre Range", lambda: new_find(document).MatchCase)
        document.Close(0)

        path = fixtures / "proprietes.docx"
        path.write_bytes(with_properties(templates[0], "Titre", "Sujet", "Demo", "Mots"))
        document = open_document(path)
        for name, changes in (
            ("valeurs par défaut", {}),
            *((f"{name} omis", {name: OMITTED}) for name in EXPORT),
            ("tout omis", dict.fromkeys(EXPORT, OMITTED)),
            *((f"{name}={value!r}", {name: value}) for name, value in EXPORT_CHANGES.items()),
        ):
            report(f"export, {name}", lambda: export(document, output / "export.pdf", **changes))
        document.Close(0)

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

        every_prefix = with_every_prefix(templates[1])
        unsupported = unsupported_templates(templates[0]) | {
            f"préfixe XML {prefix} changé": with_other_prefix(every_prefix, prefix) for prefix in PREFIXES
        }
        for number, (reason, content) in enumerate(unsupported.items()):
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
