"""Pose les mêmes questions à Word et à l'adaptateur COM : valeurs et noms inattendus, appels mal formés, fermetures.

Usage : python word_answers.py NOM_DU_PROGRAMME DOSSIER_DES_MODELES
Écrit une ligne JSON par question. Pour `Word.Application`, `seen` y ajoute ce que Word est seul à montrer.
word_answers.jsonl garde les réponses de Word. Celles de l'adaptateur COM leur sont comparées par test_com.py, et par
compare_errors.py quand il travaille avec un vrai moteur.
"""

import contextlib
import datetime
import functools
import itertools
import json
import math
import os
import shutil
import stat
import subprocess
import sys
import threading
import time
import winreg
from pathlib import Path

import pythoncom
import win32com.client
import win32con
import win32file
from installed_adapter import refuse_if_named_word
from probe_objects import OPEN, cancel_windows, count_words
from probe_word import DEFAULT_FORMAT, DOCX, ENGLISH, EXECUTE, OMITTED, OPTIONS, PDF, code, execute, replace
from raw_dates import replace_with_date, set_date

WORD = "Word.Application"
ACCOUNT = "réglages du compte Windows"
# Une valeur vide, comme celle d'une variable que VBScript n'a pas remplie. `pythoncom.Empty` omettrait l'argument.
EMPTY = win32com.client.VARIANT(pythoncom.VT_EMPTY, None)
VALUES = {
    "omis": OMITTED,
    "vide": EMPTY,
    "nul": None,
    "date": datetime.datetime(2026, 12, 23, 14, 30, tzinfo=datetime.UTC),
    **{repr(value): value for value in (0, 1, 2, 12, -1, 2**40, 1.5, 2.0, 12.4, True, False, [1])},
    **{repr(value): value for value in ("abc", "True", "vrai", " 1 ", "0", "12", "17", "")},
}
OPENING_VALUES = ("vide", "nul", "''", "'abc'", "True", "False", "-1", "0", "1", "2", "2.0", "12", "date")
# Des dates telles que COM les note : voir raw_dates.py.
SECOND = 1 / 86400
DATE = 46379  # Le 23 décembre 2026.
TIME = 0.6046875  # 14:30:45.
MOMENT = DATE + TIME
DATES = (
    # Un jour avec une heure. Dans le deuxième, le 5 janvier 2026 à 09:05:07, chaque nombre commence par un zéro.
    *(MOMENT, 46027 + 32707 * SECOND, DATE + SECOND),
    # Un jour sans heure, des heures sans jour, puis ni l'un ni l'autre.
    *(DATE, TIME, SECOND, 0.0),
    # Des fractions de seconde, que Word arrondit : la dernière change de jour.
    *(SECOND / 4, DATE + SECOND / 4, MOMENT - SECOND / 2),
    *(MOMENT + part * SECOND for part in (0.499, 0.5, 0.501)),
    *(DATE + 1 - part * SECOND for part in (0.6, 0.4)),
    # Autour du 30 décembre 1899. Avant lui, le jour est négatif, mais pas l'heure.
    *(2.0, 1.5, -0.25, -1.0, -1.25),
    # D'autres siècles, jusqu'aux limites : les années 100 et 9999.
    *(18337.0, -40346.0, -657434.0, -657434.5, 2958465.0, 2958466 - SECOND, 2958466 - SECOND / 10),
    # Des dates impossibles.
    *(-657435.0, 2958466.0, 5e6, math.inf, math.nan),
)
# Noms donnés dans un dossier qui existe.
NAMES = (
    *("nom.", "nom ", "nom.docx ", " nom.docx", ".docx", ".a.docx", "nom..docx", "sous/../nom.docx", ""),
    *(f"a{sign}b.docx" for sign in '?*<>|":\t'),
    "x" * 300 + ".docx",
)
SAVE_METHODS = ("SaveAs2", "SaveAs")
SAVES = (
    *((method, file_format) for method in SAVE_METHODS for file_format in (DOCX, DEFAULT_FORMAT, PDF)),
    ("ExportAsFixedFormat", PDF),
)
FIND_PROPERTIES = ("Text", *(name for name in EXECUTE if name not in ("FindText", "ReplaceWith", "Replace")))
TOO_LONG = "x" * 256
NETWORK_DRIVE = "N:"


def answer_to(call):
    """Fait un appel, et donne son résultat ou son erreur."""
    try:
        return {"result": call()}
    except pythoncom.com_error as error:
        # Sans le message, où Word met parfois un chemin du poste.
        return {"hresult": code(error.hresult), "scode": code((error.excepinfo or [None])[-1])}
    except AttributeError:
        # pywin32 n'a pas obtenu le numéro du membre.
        return {"python": "AttributeError"}


class Program:
    """Word ou l'adaptateur COM, avec les documents qu'il a ouverts.

    `titles` est la liste où `cancel_windows` note le titre de chaque fenêtre qu'il ferme.
    """

    def __init__(self, name, titles=None):
        self.name, self.titles = name, titles
        self.is_word = name == WORD
        self.application = win32com.client.DispatchEx(name)
        self.application.DisplayAlerts = 0
        self.opened = []

    def open(self, *arguments):
        document = self.application.Documents.Open(*arguments)
        if document is not None:
            self.opened.append(document)
        return document

    def add(self, *arguments):
        self.opened.append(self.application.Documents.Add(*arguments))
        return self.opened[-1]

    def close_all(self):
        while self.opened:
            with contextlib.suppress(pythoncom.com_error):
                self.opened.pop().Close(0)

    def quit(self):
        """Quitte sans rien enregistrer, si ce n'est pas déjà fait."""
        # Une AttributeError vient de pywin32, quand il ne peut plus demander le numéro de Quit.
        with contextlib.suppress(pythoncom.com_error, AttributeError):
            self.application.Quit(0)

    def ask(self, case, call, look=None):
        """Écrit la réponse à un appel, et ce que `look` voit ensuite si c'est Word qui répond."""
        answer = answer_to(call)
        if look and self.is_word:
            answer["seen"] = look()
        print(json.dumps({"case": case, **answer}, ensure_ascii=False), flush=True)


@contextlib.contextmanager
def denied(path, right):
    """Interdit un droit sur un fichier ou un dossier, le temps d'un essai."""
    user = f"{os.environ['USERDOMAIN']}\\{os.environ['USERNAME']}"
    subprocess.run(["icacls", path, "/deny", f"{user}:{right}"], check=True, capture_output=True)
    try:
        yield
    finally:
        subprocess.run(["icacls", path, "/remove:d", user], check=True, capture_output=True)


@contextlib.contextmanager
def locked(path):
    """Empêche tout autre programme d'ouvrir un fichier, le temps d'un essai."""
    lock = win32file.CreateFile(str(path), win32con.GENERIC_READ, 0, None, win32con.OPEN_EXISTING, 0, None)
    try:
        yield
    finally:
        lock.Close()


@contextlib.contextmanager
def network_drive(folder):
    """Fait d'un dossier de ce poste un lecteur réseau, le temps des essais."""
    # Pour la racine d'un disque, `through_network` donne un nom que `net use` refuserait : `C$\.`.
    share = through_network(folder).removesuffix(r"\.")
    subprocess.run(["net", "use", NETWORK_DRIVE, share, "/persistent:no"], check=True, capture_output=True)
    try:
        yield
    finally:
        subprocess.run(["net", "use", NETWORK_DRIVE, "/delete", "/yes"], check=True, capture_output=True)


def through_network(path):
    """Donne le nom qu'aurait un fichier de ce poste vu d'un autre."""
    return rf"\\localhost\{path.drive[0]}$\{path.relative_to(path.anchor)}"


def through_drive(path):
    """Donne le nom d'un fichier de ce poste sur le lecteur réseau."""
    return rf"{NETWORK_DRIVE}\{path.relative_to(path.anchor)}"


def name_each_way(files):
    """Nomme chaque fichier comme sur ce poste, puis sur un partage, puis sur un lecteur réseau."""
    names = {label: str(path) for label, path in files.items()}
    names |= {f"{label}, sur un partage": through_network(path) for label, path in files.items()}
    return names | {f"{label}, sur un lecteur réseau": through_drive(path) for label, path in files.items()}


def read_account():
    """Donne les réglages régionaux du compte Windows, dont dépend le texte d'une date ou d'un nombre."""
    names = {"langue": "LocaleName", "date": "sShortDate", "heure": "sTimeFormat", "virgule": "sDecimal"}
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\International") as key:
        return {label: winreg.QueryValueEx(key, name)[0] for label, name in names.items()}


def set_and_read(target, name, value):
    setattr(target, name, value)
    return getattr(target, name)


def set_date_and_read(replacement, days, language=0):
    set_date(replacement, days, language)
    return replacement.Text


def read_find(find):
    return {name: getattr(find, name) for name in FIND_PROPERTIES} | {"Replacement.Text": find.Replacement.Text}


def ask_for_numbers(program, name, thing, members):
    """Demande le numéro de chaque membre d'un objet, puis ceux de ses arguments."""
    by_number = thing._oleobj_

    def number(member):
        names = by_number.GetTypeInfo().GetNames(by_number.GetIDsOfNames(0, member))
        numbers = by_number.GetIDsOfNames(0, *names)
        return dict(zip(names, numbers if len(names) > 1 else [numbers], strict=True))

    for member in members:
        program.ask(f"numéros de {name}.{member}", functools.partial(number, member))


def ask_about_members(program, template):
    application, document = program.application, program.open(str(template), False, True)
    area = document.Content
    find = area.Find
    for name, thing, members in (
        ("Application", application, ("Visible", "DisplayAlerts", "Documents", "Quit")),
        ("Documents", application.Documents, ("Open",)),
        ("Document", document, ("Content", *SAVE_METHODS, "ExportAsFixedFormat", "PrintOut", "Close")),
        ("Range", area, ("Find",)),
        ("Find", find, (*FIND_PROPERTIES, "Replacement", "ClearFormatting", "Execute")),
        ("Replacement", find.Replacement, ("Text", "ClearFormatting")),
    ):
        ask_for_numbers(program, name, thing, members)
    program.close_all()


def ask_wrong_calls(program, template):
    """Appelle de travers, au besoin par le numéro d'un membre, car pywin32 ne permet pas toutes ces fautes."""
    application, document = program.application, program.open(str(template), False, True)
    find = document.Content.Find
    find_by_number, by_number, document_by_number = find._oleobj_, application._oleobj_, document._oleobj_
    method, read, write = pythoncom.DISPATCH_METHOD, pythoncom.DISPATCH_PROPERTYGET, pythoncom.DISPATCH_PROPERTYPUT
    for case, call in {
        "numéro d'un membre inconnu": lambda: by_number.GetIDsOfNames(0, "Inexistant"),
        "numéro d'un argument inconnu": lambda: find_by_number.GetIDsOfNames(0, "Execute", "Inexistant"),
        "nom en minuscules": lambda: by_number.GetIDsOfNames(0, "displayalerts"),
        "numéro inconnu": lambda: by_number.Invoke(99999, 0, read, True),
        "méthode lue comme une propriété": lambda: find_by_number.Invoke(31, 0, read, True),
        "propriété appelée comme une méthode": lambda: by_number.Invoke(23, 0, method, True),
        "un argument de trop": lambda: find_by_number.Invoke(31, 0, method, True, 1),
        "propriété en lecture seule": lambda: by_number.Invoke(6, 0, write, False, 1),
        "Visible lu avec un argument": lambda: by_number.Invoke(23, 0, read, True, 1),
        "Documents lu avec un argument": lambda: by_number.Invoke(6, 0, read, True, 1),
        "Content lu avec un argument": lambda: document_by_number.Invoke(41, 0, read, True, 1),
    }.items():
        program.ask(case, call)
    for name, values in (("Visible", (True, -1, None, "abc", False)), ("DisplayAlerts", (True, -1, -2, 5, "abc", 0))):
        for value in values:
            program.ask(f"{name} = {value!r}, puis relu", lambda: set_and_read(application, name, value))
    program.close_all()


def ask_about_find(program, template):
    """Donne chaque valeur aux arguments de `Find.Execute`, puis aux propriétés du `Find`."""
    document = program.open(str(template), False, True)
    found = None

    def new_find():
        """Donne un `Find` dont les propriétés diffèrent de celles d'un objet neuf et des arguments habituels."""
        if program.is_word:
            document.Content.Text = "nom Nom"
        find = document.Content.Find
        find.Text, find.MatchCase, find.Replacement.Text = "Nom", True, "Y"
        return find

    def state(find):
        return [find.Text, find.MatchCase, find.Wrap, find.Replacement.Text]

    def replace_and_read(call):
        nonlocal found
        find, found = new_find(), None
        found = call(find)
        return state(find)

    def read_text():
        return [found, document.Content.Text]

    for label, value in (VALUES | {"document": document}).items():
        for name in ("FindText", "MatchCase", "Wrap", "ReplaceWith", "Replace"):
            call = functools.partial(execute, **{name: value})
            program.ask(f"Find.Execute, {name} : {label}", lambda: replace_and_read(call), read_text)
        for name in ("Text", "MatchCase", "Wrap"):
            program.ask(f"Find.{name} : {label}", lambda: set_and_read(new_find(), name, value))
        # Word n'accepte plus rien d'un Replacement dont le Find a disparu.
        find = new_find()
        program.ask(f"Replacement.Text : {label}", lambda: set_and_read(find.Replacement, "Text", value))

    for days in DATES:
        call = functools.partial(replace_with_date, days=days)
        program.ask(f"Find.Execute, ReplaceWith : date {days}", lambda: replace_and_read(call), read_text)
        find = new_find()
        program.ask(f"Replacement.Text : date {days}", lambda: set_date_and_read(find.Replacement, days))
    call = functools.partial(replace_with_date, days=MOMENT, by_reference=True)
    program.ask("Find.Execute, ReplaceWith : date par référence", lambda: replace_and_read(call), read_text)
    # Un texte anglais commencerait par le mois. Word ne suit que les réglages du compte.
    call = functools.partial(replace_with_date, days=MOMENT, language=ENGLISH)
    program.ask("Find.Execute, ReplaceWith : date, appel en anglais", lambda: replace_and_read(call), read_text)
    find = new_find()
    english = functools.partial(set_date_and_read, days=MOMENT, language=ENGLISH)
    program.ask("Replacement.Text : date, appel en anglais", lambda: english(find.Replacement))

    others = {"FindText": "autre", "MatchCase": False, "ReplaceWith": "Z"}
    for case, call in {
        "Find.Execute, Wrap refusé": lambda: execute(find, **others | {"Wrap": "abc"}),
        "Find.Execute, ReplaceWith refusé": lambda: execute(find, **others | {"ReplaceWith": TOO_LONG}),
        "Find.Execute, date impossible": lambda: replace_with_date(find, math.inf),
        "Replacement.Text refusé": lambda: setattr(find.Replacement, "Text", TOO_LONG),
        "Replacement.Text, date impossible": lambda: set_date_and_read(find.Replacement, math.inf),
    }.items():
        find = new_find()
        program.ask(case, call)
        program.ask(f"{case} : propriétés", lambda: state(find))
    program.close_all()


def ask_about_properties(program, template):
    """Relit les propriétés d'un `Find` après chaque façon de les changer."""
    document = program.open(str(template), False, True)
    if program.is_word:
        # Certaines options n'existent que pour l'anglais.
        document.Content.LanguageID = ENGLISH
    new = read_find(document.Content.Find)
    program.ask("Find neuf", lambda: new)

    def changed(find):
        """Renvoie les propriétés qui ne sont plus celles d'un `Find` neuf."""
        return {name: value for name, value in read_find(find).items() if value != new[name]}

    def after(change):
        find = document.Content.Find
        change(find)
        return changed(find)

    options = {"MatchCase": True, "Format": True, **OPTIONS}
    for name, value in {"Text": "nom", **options}.items():
        program.ask(f"Find, {name} réglé à {value!r}", lambda: after(lambda find: setattr(find, name, value)))
    for name, value in {"FindText": "autre", "ReplaceWith": "Z", **options}.items():
        program.ask(f"Find, Execute avec {name}={value!r}", lambda: after(lambda find: execute(find, **{name: value})))
    program.ask("Find, Text de 256 caractères", lambda: after(lambda find: setattr(find, "Text", TOO_LONG)))

    def set_replacement(find, value="Y"):
        find.Replacement.Text = value

    program.ask("Find, Replacement.Text réglé", lambda: after(set_replacement))
    program.ask("Find, Replacement.Text de 256 caractères", lambda: after(lambda find: set_replacement(find, TOO_LONG)))

    area = document.Content
    find = area.Find
    find.Text, find.MatchCase, find.Forward = "nom", True, False
    set_replacement(find)
    find.ClearFormatting()
    program.ask("Find, après Find.ClearFormatting", lambda: changed(find))
    find.Replacement.ClearFormatting()
    program.ask("Find, après Replacement.ClearFormatting", lambda: changed(find))
    program.ask("Range.Find lu deux fois", lambda: changed(area.Find))
    program.ask("Document.Content lu deux fois", lambda: changed(document.Content.Find))
    program.close_all()


def ask_to_open(program, folder, template):
    """Ouvre un modèle sous plusieurs noms, puis avec chaque valeur des autres arguments."""

    def ask(case, *arguments):
        document = None

        def open_document():
            nonlocal document
            document = program.open(*arguments)
            return document and "ouvert"

        program.ask(f"Open, {case}", open_document, lambda: document and [document.Name, document.ReadOnly])
        program.close_all()

    damaged = folder / "abîmé.docx"
    damaged.write_text("Ce n'est pas un DOCX.")
    files = {
        "du modèle": template,
        "d'un dossier": folder,
        "sans extension": template.with_suffix(""),
        "d'un dossier absent": folder / "absent" / "a.docx",
        "d'un fichier abîmé": damaged,
    }
    names = {
        **name_each_way(files),
        "d'un lecteur absent": "Q:\\a.docx",
        "d'un partage absent": r"\\localhost\absent\a.docx",
        "du modèle, sur un partage, avec des barres obliques": through_network(template).replace("\\", "/"),
        "précédé de \\\\?\\": rf"\\?\{template}",
        "précédé de \\\\.\\": rf"\\.\{template}",
        "avec des barres obliques": template.as_posix(),
        "suivi d'une espace": f"{template} ",
        "précédé d'une espace": f" {template}",
        "suivi d'un point": f"{template}.",
        "suivi d'une barre": f"{template}\\",
        "entre guillemets": f'"{template}"',
        "en file:///": template.as_uri(),
        "avec ..": f"{folder}\\absent\\..\\{template.name}",
        **{repr(name[:10]): f"{folder}\\{name}" for name in NAMES},
        **{label: VALUES[label] for label in ("omis", "vide", "nul", "date", "12", "True", "''")},
    }
    for label, name in names.items():
        ask(f"nom {label}", name, False, True)
    for label, name in name_each_way({"du modèle": template}).items():
        former = program.open(str(template), False, True)

        def close_the_latter():
            """Ferme aussi le premier document si Word a rendu deux fois le même."""
            program.open(name, False, True).Close(0)
            return bool(former.Content)

        program.ask(f"Open, nom {label} déjà ouvert, puis Close : l'autre document", close_the_latter)
        program.close_all()
    ask("sans argument")
    for number, argument in enumerate(OPEN):
        for label in OPENING_VALUES:
            ask(f"{argument} : {label}", str(template), *[OMITTED] * number, VALUES[label])
    with denied(template, "(RD)"):
        for label, name in name_each_way({"lecture interdite": template}).items():
            ask(label, name, False, True)
    with locked(template):
        for label, name in name_each_way({"fichier verrouillé": template}).items():
            ask(label, name, False, True)
    with open(template, "r+b"):
        for label, name in name_each_way({"tenu en écriture ailleurs": template}).items():
            for value in (True, False):
                ask(f"{label}, ReadOnly={value}", name, False, value)
    # Word s'est montré pour demander quoi faire de ce fichier, et le resterait.
    program.application.Visible = False


def ask_to_save(program, folder, template):
    """Enregistre sous plusieurs noms, puis avec chaque valeur du format et de l'argument suivant."""
    numbers = itertools.count()
    read_only, busy, other = folder / "lecture-seule.docx", folder / "verrouillé.docx", folder / "ouvert.docx"
    for path in (read_only, busy, other):
        shutil.copyfile(template, path)
    read_only.chmod(stat.S_IREAD)
    forbidden = folder / "interdit"
    forbidden.mkdir()
    files = {
        "d'un fichier en lecture seule": read_only,
        "d'un fichier verrouillé": busy,
        "d'un dossier interdit": forbidden / "a.docx",
        "d'un dossier absent": folder / "absent" / "nom",
        "du modèle ouvert": template,
    }

    def new_folder(subfolder=""):
        # Le nom du dossier numéroté ne doit pas paraître dans une réponse : une question de plus changerait les autres.
        path = folder / f"sortie-{next(numbers)}" / subfolder
        path.mkdir(parents=True)
        return path

    def ask(case, method, *arguments, opened=template):
        before = {path: path.stat().st_mtime_ns for path in folder.rglob("*")}
        document = program.open(str(opened), False, True)

        def written():
            changed = [path for path in sorted(folder.rglob("*")) if before.get(path) != path.stat().st_mtime_ns]
            return [path for path in changed if path.is_file() and path.name[0] != "~"]

        def save():
            # Par son numéro, car pywin32 convertirait certains arguments.
            by_number = document._oleobj_
            by_number.Invoke(by_number.GetIDsOfNames(0, method), 0, pythoncom.DISPATCH_METHOD, True, *arguments)
            return [path.name for path in written()]

        def look():
            """Début de chaque fichier écrit, et nom que le document a ensuite."""
            return [[repr(path.read_bytes()[:4]) for path in written()], document.Name]

        program.ask(f"{method}, {case}", save, look)
        program.close_all()

    for method, file_format in SAVES:
        names = {
            **name_each_way(files),
            "d'un nouveau fichier, sur un partage": through_network(new_folder() / "nom"),
            "d'un nouveau fichier, sur un lecteur réseau": through_drive(new_folder() / "nom"),
            "d'un dossier existant": str(new_folder("dossier")),
            "d'un lecteur absent": "Q:\\a.docx",
            "d'un partage absent": r"\\localhost\absent\nom",
            "avec des barres obliques": new_folder().as_posix() + "/nom.docx",
            **{repr(name[:10]): f"{new_folder()}\\{name}" for name in NAMES},
            **{label: VALUES[label] for label in ("omis", "vide", "nul", "''")},
        }
        with denied(forbidden, "(OI)(CI)(W)"), locked(busy):
            for label, name in names.items():
                ask(f"format {file_format}, nom {label}", method, name, file_format)
        for label, name in name_each_way({"d'un autre document ouvert": other}).items():
            program.open(str(other), False, False)
            ask(f"format {file_format}, nom {label}", method, name, file_format)
        for place, name in {"un partage": through_network, "un lecteur réseau": through_drive}.items():
            for label, path in {"du modèle ouvert": template, "d'un autre document ouvert": other}.items():
                program.open(name(other), False, False)
                case = f"format {file_format}, nom {label}, tous ouverts sur {place}"
                ask(case, method, name(path), file_format, opened=name(template))

    for method in (*SAVE_METHODS, "ExportAsFixedFormat"):
        for label, value in VALUES.items():
            ask(f"format : {label}", method, f"{new_folder()}\\nom", value)
        # Aucun nombre : après l'export, Windows ouvrirait le PDF.
        for label in ("vide", "nul", "'abc'"):
            ask(f"argument suivant : {label}", method, f"{new_folder()}\\nom", PDF, VALUES[label])
        ask("format inconnu et dossier absent", method, f"{folder}\\absent\\nom", 9999)
        ask("aucun argument", method)
        for extension in (".pdf", ".doc"):
            ask(f"nom en {extension}, seul", method, f"{new_folder()}\\nom{extension}")


def ask_to_save_without_name(program, folder, template):
    """Enregistre sans nom, avec chacune des deux méthodes, un document ouvert en écriture."""
    for method in SAVE_METHODS:
        path, new = folder / f"en-ecriture-{method}.docx", folder / f"nouveau-{method}.docx"
        shutil.copyfile(template, path)
        document = program.open(str(path), False, False)

        def save(file, *arguments):
            before = file.read_bytes()
            getattr(document, method)(*arguments)
            return file.read_bytes() != before

        def ask(case, *arguments):
            program.ask(f"{method} sans nom, {case} : fichier changé", lambda: save(*arguments))

        replace(document, "{{nom}}", "Dupont")
        ask("en écriture", path)
        getattr(document, method)(str(new), DOCX)
        replace(document, "Dupont", "Martin")
        ask(f"après un autre {method}", new)
        for before, after, file_format in (("Martin", "Durand", DOCX), ("Durand", "Moreau", DEFAULT_FORMAT)):
            replace(document, before, after)
            ask(f"format {file_format}", new, OMITTED, file_format)
        program.close_all()


def ask_two_mistakes(program, template):
    """Fait deux fautes dans la même demande."""
    document = program.open(str(template), False, True)
    find = document.Content.Find
    program.ask("valeur trop longue, repère absent", lambda: replace(document, "{{absent}}", TOO_LONG))
    document.Close(0)
    program.ask("valeur trop longue, document fermé", lambda: execute(find, ReplaceWith=TOO_LONG))
    path = str(template.with_name("trop-tard"))
    for method in SAVE_METHODS:
        program.ask(f"{method}, format inconnu et document fermé", lambda: getattr(document, method)(path, 9999))


def ask_with_save_changes(program, template):
    """Donne chaque valeur à `SaveChanges`, pour un document sans modification."""
    for label, value in VALUES.items():
        document = program.open(str(template), False, True)
        program.ask(f"Close, SaveChanges : {label}", lambda: document.Close(value))
        program.close_all()
    for label in ("nul", "'abc'", "12"):
        program.ask(f"Quit, SaveChanges : {label}", lambda: program.application.Quit(VALUES[label]))


def list_calls(program, template, other):
    """Remplit un document, et renvoie avec lui les appels qu'une application cliente peut faire sur ses objets."""
    application = program.application
    documents, document = application.Documents, program.open(str(template), False, True)
    area = document.Content
    find = area.Find
    replacement = find.Replacement
    too_late = str(other.with_name("trop-tard"))
    replace(document, "{{nom}}", "Dupont")
    # pywin32 demande le numéro d'un membre lors de son premier emploi. Une fois Word quitté, c'est trop tard.
    for thing, names in (
        (document, ("Content", *SAVE_METHODS, "ExportAsFixedFormat", "Close")),
        (find, ("Text", "MatchCase", "ClearFormatting", "Execute")),
        (replacement, ("Text", "ClearFormatting")),
    ):
        for name in names:
            getattr(thing, name)
    return document, {
        "Application.Documents": lambda: bool(application.Documents),
        "Application.Visible": lambda: application.Visible,
        "Application.Visible = False": lambda: setattr(application, "Visible", False),
        "Documents.Open": lambda: application.Documents.Open(str(other), False, True).Close(0),
        "Documents.Open, Documents gardé": lambda: documents.Open(str(other), False, True).Close(0),
        "Document.Content": lambda: bool(document.Content),
        "Document.SaveAs2": lambda: document.SaveAs2(too_late, DOCX),
        "Document.SaveAs": lambda: document.SaveAs(too_late, DOCX),
        "Document.ExportAsFixedFormat": lambda: document.ExportAsFixedFormat(too_late, PDF),
        "Document.Close": lambda: document.Close(0),
        "Range.Find": lambda: bool(area.Find),
        "Find.Text": lambda: find.Text,
        "Find.Text = 'x'": lambda: setattr(find, "Text", "x"),
        "Find.MatchCase = True": lambda: setattr(find, "MatchCase", True),
        "Find.ClearFormatting": lambda: find.ClearFormatting(),
        "Find.Replacement": lambda: bool(find.Replacement),
        "Find.Execute": lambda: execute(find),
        "Find.Wrap, jamais lu jusque-là": lambda: find.Wrap,
        "Replacement.Text": lambda: replacement.Text,
        "Replacement.Text = 'x'": lambda: setattr(replacement, "Text", "x"),
        "Replacement.ClearFormatting": lambda: replacement.ClearFormatting(),
        "Application.Quit": lambda: application.Quit(0),
    }


def wait_for_word_to_end():
    """Attend une minute au plus la fin de tous les Word, et dit s'ils ont fini."""
    deadline = time.monotonic() + 60
    while count_words() and time.monotonic() < deadline:
        time.sleep(0.5)
    return not count_words()


def ask_too_late(program, template, other):
    """Emploie des objets dont le document est fermé, puis dont le programme est quitté."""

    def ask_all(moment, calls):
        for name, call in calls.items():
            program.ask(f"{moment}, {name}", call)

    document, calls = list_calls(program, template, other)
    document.Close(0)
    del calls["Application.Quit"]
    ask_all("après Close", calls)
    _, calls = list_calls(program, template, other)
    program.ask("Quit(0) avec un document modifié", lambda: program.application.Quit(0))
    # D'ici là, Word répond encore un instant, puis avec un autre code.
    wait_for_word_to_end()
    ask_all("une fois Word arrêté", calls)


def ask_to_share(name, template, titles):
    """Ouvre un modèle qui est déjà ouvert, en écriture, dans un autre Word."""
    first, second = Program(name), Program(name)
    try:
        first.open(str(template), False, False)
        for read_only in (True, False):
            titles.clear()
            second.ask(
                f"Open, ouvert dans un autre Word, ReadOnly={read_only}",
                lambda: second.open(str(template), False, read_only) and "ouvert",
                lambda: [*titles, *(document.ReadOnly for document in second.opened)],
            )
            second.close_all()
    finally:
        second.quit()
        first.quit()


# Pour chaque départ : si le modèle est ouvert en lecture seule, puis ce qui est fait du document.
DEPARTURES = (
    (True, "ouvert"),
    (True, "repère absent"),
    (True, "remplacé"),
    (True, "remplacé", "PDF"),
    (True, "remplacé", "DOCX"),
    (True, "remplacé", "DOCX", "PDF", "repère absent"),
    (True, "remplacé", "DOCX", "remplacé de nouveau"),
    (True, "remplacé", "fermé"),
    (False, "ouvert"),
    (False, "repère absent"),
    (False, "remplacé"),
    (False, "remplacé", "PDF"),
    (True, "remplacé", "PDF par SaveAs"),
    (True, "remplacé", "DOCX par SaveAs"),
    (True, "remplacé", "DOCX par SaveAs", "PDF par SaveAs", "repère absent"),
    (True, "remplacé", "DOCX par SaveAs", "remplacé de nouveau"),
    (False, "remplacé", "PDF par SaveAs"),
)


def ask_to_leave(name, folder, template, titles, departures=DEPARTURES):
    """Ferme ou quitte sans argument, selon ce qui a été fait depuis l'ouverture."""
    numbers = itertools.count()

    def save(document, suffix, file_format, method="SaveAs2"):
        getattr(document, method)(str(folder / f"rendu-{next(numbers)}.{suffix}"), file_format)

    def read_files():
        return {file: file.read_bytes() for kind in ("a-fermer", "rendu") for file in folder.glob(f"{kind}-*.docx")}

    steps = {
        "remplacé": lambda document: replace(document, "{{nom}}", "Dupont"),
        "remplacé de nouveau": lambda document: replace(document, "Dupont", "Martin"),
        "repère absent": lambda document: replace(document, "{{absent}}", "Dupont"),
        "DOCX": lambda document: save(document, "docx", DOCX),
        "PDF": lambda document: save(document, "pdf", PDF),
        "DOCX par SaveAs": lambda document: save(document, "docx", DOCX, "SaveAs"),
        "PDF par SaveAs": lambda document: save(document, "pdf", PDF, "SaveAs"),
        "Saved = True": lambda document: setattr(document, "Saved", True),
        "Saved = False": lambda document: setattr(document, "Saved", False),
        "fermé": lambda document: document.Close(0),
    }
    for read_only, *case in departures:
        program = Program(name)
        for method in ("Close", "Quit"):
            path = folder / f"a-fermer-{next(numbers)}.docx"
            shutil.copyfile(template, path)
            document = program.open(str(path), False, read_only)
            for step in case:
                steps.get(step, lambda _: None)(document)
            titles.clear()
            before = read_files()

            def look():
                """Fenêtres ouvertes et fichiers récrits, puis si Word a fini, pour `Quit`."""
                # Le temps que Word ouvre sa fenêtre.
                time.sleep(1.5)
                ended = [wait_for_word_to_end()] if method == "Quit" else []
                after = read_files()
                rewritten = [file.name.rpartition("-")[0] for file in after if after[file] != before.get(file)]
                # Une fenêtre lente à se fermer est notée deux fois.
                return [list(dict.fromkeys(titles)), rewritten, *ended]

            leave = document.Close if method == "Close" else program.application.Quit
            program.ask(f"{method}() après {', '.join(case)}, ReadOnly={read_only}", leave, look)
            if method == "Close":
                program.close_all()
        program.quit()


def main(name, fixtures):
    if name == WORD:
        refuse_if_named_word()
    folder = Path(fixtures).resolve()
    template, titles = folder / "template-limites.docx", []
    threading.Thread(target=cancel_windows, args=(titles,), daemon=True).start()
    program = Program(name)
    try:
        program.ask(ACCOUNT, read_account)
        ask_about_members(program, template)
        ask_wrong_calls(program, template)
        ask_about_find(program, template)
        ask_about_properties(program, template)
        with network_drive(Path(folder.anchor)):
            ask_to_open(program, folder, template)
            ask_to_save(program, folder, template)
        ask_to_save_without_name(program, folder, template)
        ask_two_mistakes(program, template)
        ask_with_save_changes(program, template)
        ask_too_late(program, template, folder / "template.docx")
    finally:
        program.quit()
    ask_to_share(name, template, titles)
    ask_to_leave(name, folder, template, titles)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
