"""Pose à Word et à l'adaptateur COM d'autres questions, celles d'un script AutoIt ou d'une macro enregistrée.

Usage : python application_answers.py NOM_DU_PROGRAMME DOSSIER_DES_MODELES [SUJET...]
Écrit une ligne JSON par question, comme word_answers.py, qu'il complète. application_answers.jsonl garde les réponses
de Word.
"""

import contextlib
import functools
import itertools
import operator
import re
import shutil
import stat
import sys
import threading
import zipfile
from pathlib import Path

import pythoncom
import raw_dates
import win32api
import win32com.client
from check_same import content
from damaged_docx import as_kind, damaged
from docx_text import texts as read_texts
from installed_adapter import refuse_if_named_word
from old_doc import old_doc
from probe_objects import cancel_windows
from probe_word import (
    DEFAULT_FORMAT,
    DOCX,
    EXPORT,
    FIND_CONTINUE,
    FIND_STOP,
    OMITTED,
    PDF,
    STORY,
    execute,
    execute_only,
    replace,
)
from unsupported_docx import (
    CORE_PROPERTIES,
    DATES,
    FIELD_PLACES,
    FIELDS,
    field,
    with_body,
    with_compatibility_mode,
    with_properties,
    with_style,
)
from word_answers import (
    EMPTY,
    NETWORK_DRIVE,
    VALUES,
    WORD,
    Program,
    ask_for_numbers,
    ask_to_leave,
    denied,
    locked,
    name_each_way,
    network_drive,
    read_find,
    set_and_read,
    through_network,
    wait_for_word_to_end,
)
from word_layout import REFUSED_VALUES, describe

FIND_ASK = 2
# « +a » ouvre a.docx, « ~a » sans fenêtre, et « !a » en abandonnant ce qui est ouvert (`Revert`). « *a » l'active,
# « >a » l'enregistre sous un autre nom, et « -a » le ferme.
SEQUENCES = (
    "+a +b +c +d *b -b -d -a",
    "+a +b +c *a +d -d -a",
    "+a +b +c *b *a -a",
    "+a +b +a -b",
    "+a +b -a",
    "+a ~b +c -c -a *b",
    "+a ~b +b",
    "+a +b ~a",
    "+a +b +c !a",
    "+a +b >a",
)
OPENINGS = {"+": (), "~": (*[OMITTED] * 8, False), "!": (*[OMITTED] * 3, True)}
# Suites de gestes de la sélection, chacune depuis le début d'un document qui a ce titre. « début » y revient, et
# « Content » ou « Selection » y remplacent un texte partout. Les autres textes sont cherchés, sans être remplacés.
SEARCH_TITLE = "{{ville}} ou {{ville}}, {{rue}}, puis {{ville}} [[["
SEARCHES = (
    "{{ville}} | {{ville}} | {{ville}} | {{ville}} | {{ville}}",
    "{{ville}} | début | {{ville}} | {{ville}} | {{ville}} | {{ville}}",
    "{{ville}} | enregistrer | {{ville}} | {{ville}} | {{ville}}",
    "{{ville}} | {{rue}} | {{ville}} | {{ville}} | {{ville}}",
    "{{rue}} | {{ville}} | {{rue}}",
    "{{ville}} | ville | ville | ville | ville",
    "{{ville}} | {{ville}} ou | {{ville}}",
    "{{ville}} | sans la casse : {{VILLE}} | sans la casse : {{VILLE}} | sans la casse : {{VILLE}}",
    "[[ | [[",
    "[[ | [ | [ | [ | [",
    "{{ville}} | Content : {{absent}} | {{ville}} | {{ville}} | {{ville}}",
    "{{ville}} | Content : {{rue}} | {{ville}} | {{ville}} | {{ville}}",
    "Content : {{ville}} | Dupont | Dupont | Dupont | Dupont",
    "Selection : {{ville}} | Dupont | Dupont | Dupont | Dupont",
    "{{rue}} | Selection : {{ville}} | {{ville}}",
    "Wrap=1 : {{ville}} | {{ville}} | {{ville}} | {{ville}}",
    "{{rue}} | Wrap=1 : {{ville}} | {{ville}}",
)
# Les mêmes gestes, où « taper : x » écrit x à la place de la sélection, et « ne rien taper » un texte vide.
TYPINGS = (
    "{{ville}} | taper : Lyon | {{ville}} | taper : Lyon | {{ville}} | taper : Lyon | {{ville}}",
    "{{ville}} | taper : <{{ville}}> | {{ville}} | taper : Lyon | {{ville}} | taper : Lyon | {{ville}}",
    "{{ville}} | taper : un\ndeux | {{ville}} | taper : \r | {{ville}} | taper : un\r\n\n\rdeux\n | {{ville}}",
    '{{ville}} | taper : ^p ^& "l\'été"\tet\vaprès | {{ville}} | taper : Lyon',
    "{{ville}} | ne rien taper | {{ville}} | taper : Lyon | {{ville}}",
    "{{ville}} | ne rien taper | taper : Lyon | {{ville}}",
    "{{ville}} | taper : Lyon | ne rien taper | {{ville}} | taper : Paris",
    "ne rien taper | {{ville}} | taper : Lyon",
    "{{ville}} | {{absent}} | taper : Lyon | {{ville}}",
    "{{rue}} | {{ville}} | {{ville}} | taper : Lyon | {{ville}}",
    "{{rue}} | taper : Lyon | {{ville}} | taper : Lyon | {{ville}}",
    "ville | taper : Lyon | {{ville}} | {{Lyon}} | début | {{Lyon}} | taper : Lyon",
    "{{ville}} ou | taper : Lyon | {{ville}}",
    "sans la casse : {{VILLE}} | taper : Lyon | sans la casse : {{VILLE}} | taper : Paris",
    "[[ | taper : x | [[ | [ | taper : y | [",
    "{{ville}} | taper : Lyon | début | Lyon | taper : Paris | Lyon | {{ville}}",
    "{{ville}} | taper : Lyon | enregistrer | {{ville}} | taper : Lyon | {{ville}}",
    "{{ville}} | Content : {{absent}} | taper : Lyon | {{ville}}",
    "Content : {{rue}} | {{ville}} | taper : Lyon | Dupont | taper : Paris",
    "taper : Lyon | {{ville}}",
    "{{ville}} | taper : Ly | taper : on | {{ville}}",
    "{{ville}} | Content : {{rue}} | taper : Lyon | {{ville}}",
    "{{ville}} | taper : Lyon | Selection : {{ville}} | {{ville}}",
    "[ | [[ | taper : x | [",
)
# Mises en forme d'un repère, en plus de celles de template-emplacements.docx : la valeur tapée les garde-t-elle ?
FORMATS = (
    *(f"<w:{name}/>" for name in ("rtl", "cs", "noProof", "caps", "smallCaps", "dstrike", "emboss", "imprint")),
    *(f"<w:{name}/>" for name in ("outline", "shadow", "webHidden")),
    *(f'<w:rFonts w:hint="{hint}"/>' for hint in ("eastAsia", "cs")),
    *('<w:lang w:val="en-US"/>', '<w:lang w:val="ja-JP" w:eastAsia="ja-JP"/>', '<w:lang w:bidi="ar-SA"/>'),
    *('<w:rStyle w:val="Arabe"/>', '<w:color w:val="4472C4" w:themeColor="accent1"/>'),
    *('<w:u w:val="wave" w:color="FF0000"/>', '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'),
    *('<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>', '<w:vertAlign w:val="superscript"/>'),
    *('<w:position w:val="6"/>', '<w:spacing w:val="40"/>', '<w:w w:val="150"/>', '<w:kern w:val="28"/>'),
    *('<w:fitText w:val="2000" w:id="1"/>', '<w:em w:val="dot"/>', '<w:effect w:val="blinkBackground"/>'),
    *('<w:snapToGrid w:val="0"/>', '<w:bCs/><w:iCs/><w:szCs w:val="40"/>'),
)
INDEXES = {
    **{repr(value): value for value in (1, 2, 3, 4, 0, -1, 1.0, 1.5, 2.5, 2**40, True, "1", "")},
    **{repr(value): value for value in ("a.docx", "A.DOCX", "a", "absent.docx", "autre\\a.docx")},
    "vide": EMPTY,
    "nul": None,
    "omis": OMITTED,
}
# Les numéros d'`Application.Documents` et de `Selection.TypeText`.
DOCUMENTS, TYPE_TEXT = 6, 507
METHOD_OR_READ = pythoncom.DISPATCH_METHOD | pythoncom.DISPATCH_PROPERTYGET
PROPERTIES = ("Name", "FullName", "Path", "ReadOnly", "Saved")
CHANGING = re.compile(rb"D:[\d+'Z-]+|<[\dA-F]{32}>|uuid:[\dA-F-]{36}|\d{4}-\d\d-\d\dT[\d:+Z-]+")


def hide(value, folder):
    """Retire d'un texte le dossier des essais, qui change à chaque fois."""
    if isinstance(value, str):
        for name in (through_network(folder), str(folder), win32api.GetShortPathName(str(folder))):
            value = re.sub(re.escape(name), "…", value, flags=re.IGNORECASE)
    return value


def read_properties(document, folder):
    return {name: hide(getattr(document, name), folder) for name in PROPERTIES}


def call_by_number(thing, number, *arguments):
    """Appelle un membre comme VBScript, qui demande à la fois une méthode et la lecture d'une propriété."""
    return thing._oleobj_.Invoke(number, 0, METHOD_OR_READ, True, *arguments)


def set_find(find, text, **values):
    find.Text, find.Replacement.Text = text, "Dupont"
    for name, value in values.items():
        setattr(find, name, value)


def replace_with(find, **values):
    """Remplace partout, avec les réglages de cet objet et ces seuls arguments."""
    return execute_only(find, **values, Replace=2)


def bounds(selection):
    """Donne le début et la fin de la sélection."""
    return [selection.Start, selection.End]


def read_parts(path):
    """Donne chaque partie d'un DOCX, ou un PDF sans ses dates ni ses identifiants, que Word change à chaque fois.

    Dans les tests de l'adaptateur COM, le faux moteur ne rend ni l'un ni l'autre.
    """
    return content(path) if zipfile.is_zipfile(path) else {"": CHANGING.sub(b"", path.read_bytes())}


def fill_and_save(document, path, *arguments, method="SaveAs2", file_format=DOCX):
    """Remplit un document, l'enregistre avec ces arguments, le ferme, et donne ce que `read_parts` lit du fichier."""
    path.unlink(missing_ok=True)
    replace(document, "{{nom}}", "Dupont")
    try:
        getattr(document, method)(str(path), file_format, *arguments)
    finally:
        document.Close(0)
    return read_parts(path)


def ask_without_document(program, folder):
    application = program.application
    documents = application.Documents
    ask_for_numbers(program, "Application", application, ("ActiveDocument", "Version"))
    ask_for_numbers(program, "Documents", documents, ("_NewEnum", "Count", "Item"))
    for case, call in {
        "Version": lambda: application.Version,
        "ActiveDocument": lambda: application.ActiveDocument.Name,
        "Documents.Count": lambda: documents.Count,
        "Documents(1)": lambda: documents(1).Name,
        "Documents('a.docx')": lambda: documents("a.docx").Name,
        "For Each": lambda: [document.Name for document in documents],
    }.items():
        program.ask(f"sans document, {case}", call)


def ask_which_is_active(program, folder):
    """Suit le document actif et l'ordre de `Documents` d'une étape à l'autre."""
    application = program.application

    def read_active():
        return application.ActiveDocument.Name

    def read_all():
        documents = application.Documents
        return [documents(number).Name for number in range(1, documents.Count + 1)]

    asked = set()
    for sequence in SEQUENCES:
        opened, done = {}, ""
        for step in sequence.split():
            action, name = step
            path = str(folder / f"{name}.docx")
            if action in OPENINGS:
                opened[name] = program.open(path, False, True, *OPENINGS[action])
            elif action == "*":
                opened[name].Activate()
            elif action == ">":
                opened[name].SaveAs2(str(folder / f"{name}-2.docx"), DOCX)
            else:
                opened.pop(name).Close(0)
            done = f"{done} {step}".strip()
            # Plusieurs suites commencent de la même façon.
            if done not in asked:
                asked.add(done)
                program.ask(f"{done} : ActiveDocument", read_active)
                program.ask(f"{done} : Documents", read_all)
        program.close_all()


def ask_to_come_to_front(program, folder):
    """Demande au programme de passer au premier plan, caché puis visible, et regarde ce que cela change."""
    application = program.application
    ask_for_numbers(program, "Application", application, ("Activate",))
    # Sans parenthèses, comme Teamworks : pywin32 n'appelle rien, mais demande si le membre existe.
    program.ask("Application.Activate sans parenthèses", lambda: callable(application.Activate))
    for visible in (False, True):
        application.Visible = visible
        program.ask(
            f"Visible={visible}, sans document, Application.Activate",
            lambda: [application.Activate(), application.Visible],
        )
        first, _ = (program.open(str(folder / f"{name}.docx"), False, True) for name in "ab")
        first.Activate()
        program.ask(
            f"Visible={visible}, deux documents, Application.Activate",
            lambda: [application.Activate(), application.Visible, application.ActiveDocument.Name],
        )
        program.close_all()


def ask_for_a_document(program, folder):
    """Demande un document par son numéro ou son nom, dont deux du même nom."""
    documents = program.application.Documents
    for name in ("a", "b", "autre/a"):
        program.open(str(folder / f"{name}.docx"), False, True)

    def path_of(document):
        return Path(document.FullName).relative_to(folder).as_posix()

    paths = {"chemin": str(folder / "a.docx"), "CHEMIN": str(folder / "a.docx").upper()}
    paths["chemin avec .."] = rf"{folder}\autre\..\a.docx"
    paths["chemin avec des barres obliques"] = (folder / "a.docx").as_posix()
    for label, index in (INDEXES | paths).items():
        program.ask(f"Documents({label})", lambda: path_of(documents(index)))
    for index in (1, "b.docx"):
        program.ask(f"Documents.Item({index!r})", lambda: path_of(documents.Item(index)))
    # VBScript demande `Documents(1)` en un seul appel, à l'objet Application.
    for index in (1, "b.docx", 9, "absent.docx", None):
        at_once = functools.partial(call_by_number, program.application, DOCUMENTS, index)
        program.ask(f"Documents({index!r}) en un appel", lambda: path_of(win32com.client.Dispatch(at_once())))

    def start_a_walk():
        kind = pythoncom.VT_UNKNOWN, 0
        walker = documents._oleobj_.InvokeTypes(pythoncom.DISPID_NEWENUM, 0, METHOD_OR_READ, kind, ())
        return walker.QueryInterface(pythoncom.IID_IEnumVARIANT)

    def take(walker, count):
        return [path_of(win32com.client.Dispatch(one)) for one in walker.Next(count)]

    def go_back():
        walker = start_a_walk()
        seen = take(walker, 2)
        walker.Reset()
        return [seen, take(walker, 1)]

    def skip(count):
        walker = start_a_walk()
        walker.Skip(count)
        return take(walker, 1)

    def copy():
        walker = start_a_walk()
        take(walker, 1)
        other = walker.Clone()
        return [take(walker, 1), take(other, 5)]

    def open_then(act):
        """Ouvre un document juste après le début d'un parcours, puis prend tout ce qui reste."""
        walker = start_a_walk()
        program.open(str(folder / "c.docx"), False, True)
        act(walker)
        seen = take(walker, 5)
        program.opened.pop().Close(0)
        return seen

    program.ask("parcours, trois à la fois", lambda: take(start_a_walk(), 3))
    program.ask("parcours, cinq à la fois", lambda: take(start_a_walk(), 5))
    program.ask("parcours, repris du début", go_back)
    for count in (0, 1, 2, 3, 9):
        program.ask(f"parcours, {count} sautés", functools.partial(skip, count))
    program.ask("parcours, copié en chemin", copy)
    program.ask("parcours, document ouvert avant le premier pas", lambda: open_then(lambda _: None))
    program.ask("parcours, document ouvert, puis repris du début", lambda: open_then(lambda walker: walker.Reset()))

    def walk(act):
        """Parcourt les documents, en faisant quelque chose à chacun."""
        seen = []
        for document in documents:
            seen.append(path_of(document))
            act(document)
        return [seen, documents.Count]

    def open_another(_):
        if documents.Count < 5:
            program.open(str(folder / "c.docx"), False, True)

    def close_others(document):
        for other in [other for other in program.opened if other.FullName != document.FullName]:
            program.opened.remove(other)
            other.Close(0)

    def close_next(_):
        """Ferme le document qui suit. Un troisième reste ouvert après lui."""
        if documents.Count == 3:
            program.opened.pop(1).Close(0)

    program.ask("For Each", lambda: walk(lambda _: None))
    program.ask("For Each, en ouvrant un document", lambda: walk(open_another))
    program.ask("For Each, en fermant les autres", lambda: walk(close_others))
    program.close_all()
    for case, act in {"chaque document": lambda document: document.Close(0), "le suivant": close_next}.items():
        for name in ("a", "b", "autre/a"):
            program.open(str(folder / f"{name}.docx"), False, True)
        program.ask(f"For Each, en fermant {case}", lambda: walk(act))
        program.close_all()


def ask_about_state(program, folder):
    """Lit les propriétés d'un document après chaque étape, puis tente de les changer."""
    path, read = folder / "suivi.docx", functools.partial(read_properties, folder=folder)
    steps = {
        "repère absent": lambda document: replace(document, "{{absent}}", "x"),
        "remplacé": lambda document: replace(document, "{{nom}}", "Dupont"),
        "PDF": lambda document: document.SaveAs2(str(folder / "rendu"), PDF),
        "Saved = True": lambda document: setattr(document, "Saved", True),
        "remplacé de nouveau": lambda document: replace(document, "Dupont", "Martin"),
        "Saved = False": lambda document: setattr(document, "Saved", False),
        "DOCX": lambda document: document.SaveAs2(str(folder / "rendu"), DOCX),
        "modifié ensuite": lambda document: replace(document, "Martin", "Durand"),
    }
    for read_only in (True, False):
        shutil.copyfile(folder / "a.docx", path)
        document = program.open(str(path), False, read_only)
        program.ask(f"propriétés, ReadOnly={read_only}, ouvert", lambda: read(document))
        for step, act in steps.items():
            program.ask(f"propriétés, ReadOnly={read_only}, {step}", lambda: [act(document), read(document)][1])
        program.close_all()

    names = {
        "en majuscules": str(path).upper(),
        "avec ..": rf"{folder}\autre\..\{path.name}",
        "avec des barres obliques": path.as_posix(),
        "court": win32api.GetShortPathName(str(path)),
    }
    for label, name in names.items():
        document = program.open(name, False, True)
        program.ask(f"propriétés, nom {label}", lambda: read(document))
        program.close_all()

    def ask_when(case):
        document = program.open(str(path), False, False)
        program.ask(f"propriétés, fichier {case}", lambda: read(document))
        replace(document, "{{nom}}", "Dupont")
        program.ask(f"SaveAs2 sans nom, fichier {case}", lambda: document.SaveAs2())
        program.close_all()

    path.chmod(stat.S_IREAD)
    ask_when("en lecture seule")
    path.chmod(stat.S_IWRITE)
    # Refuser tout le droit d'écriture (« W ») empêcherait aussi de lire.
    with denied(path, "(WD,AD)"):
        ask_when("interdit en écriture")
    with network_drive(folder):
        shared = {"d'un partage": through_network(path), "à la racine d'un lecteur": rf"{NETWORK_DRIVE}\{path.name}"}
        for label, name in shared.items():
            document = program.open(name, False, True)
            program.ask(f"propriétés, fichier {label}", lambda: read(document))
            program.ask(f"SaveAs2 sans nom, fichier {label}", lambda: document.SaveAs2())
            program.close_all()

    document = program.open(str(path), False, True)
    ask_for_numbers(program, "Document", document, ("Activate", *PROPERTIES))
    for name in ("Name", "FullName", "Path", "ReadOnly"):
        program.ask(f"Document.{name} réglé", lambda: setattr(document, name, "x"))
    for label, value in VALUES.items():
        program.ask(f"Document.Saved : {label}", lambda: set_and_read(document, "Saved", value))
    program.close_all()


def ask_about_range(program, folder):
    document = program.open(str(folder / "a.docx"), False, True)
    ask_for_numbers(program, "Document", document, ("Range",))
    ask_for_numbers(program, "Find", document.Content.Find, ("Found",))
    for label, values in {
        "": (),
        "omis, omis": (OMITTED, OMITTED),
        "nul": (None,),
        "vide": (EMPTY,),
        "0": (0,),
        "0, 5": (0, 5),
    }.items():
        program.ask(f"Range({label}).Find", lambda: execute(document.Range(*values).Find, FindText="{{absent}}"))
    for text in ("{{nom}}", "{{absent}}"):
        one = document.Range().Find
        program.ask(f"Range().Find, {text}, puis Found", lambda: [execute(one, FindText=text), one.Found])
    # VBScript et AutoIt demandent à la fois une méthode et la lecture d'une propriété.
    number, method, read = 2000, pythoncom.DISPATCH_METHOD, pythoncom.DISPATCH_PROPERTYGET
    for label, kind in {"méthode": method, "propriété": read, "les deux": METHOD_OR_READ}.items():
        program.ask(f"Range appelé comme {label}", lambda: document._oleobj_.Invoke(number, 0, kind, True) is not None)

    area = document.Content
    find = area.Find
    program.ask("Found, Find neuf", lambda: find.Found)
    for text in ("{{prenom}}", "{{absent}}", "{{telephone}}"):
        execute(find, FindText=text)
        program.ask(f"Found, après {text}", lambda: find.Found)
    with contextlib.suppress(pythoncom.com_error):
        execute(find, FindText="{{absent}}", Wrap="abc")
    program.ask("Found, après une erreur", lambda: find.Found)
    program.ask("Found, relu depuis le même Range", lambda: area.Find.Found)
    program.ask("Found, relu depuis un autre Range", lambda: document.Content.Find.Found)
    program.ask("Found réglé", lambda: setattr(find, "Found", False))
    program.close_all()
    program.ask("Range, document fermé", lambda: document.Range() is not None)
    program.ask("Range gardé, document fermé", lambda: area.Find is not None)


def ask_about_selection(program, folder):
    """Remplace par `Selection.Find`, comme une macro enregistrée, et relit ses réglages d'un document à l'autre."""
    application = program.application

    def read():
        find = application.Selection.Find
        return read_find(find) | {"Found": find.Found}

    def look():
        """Dit si le remplacement a déplacé la sélection."""
        selection = application.Selection
        return [selection.Start, selection.End, selection.StoryType]

    def ask_after(step, call=None):
        """Fait une étape, puis relit les réglages."""
        if call:
            program.ask(f"Selection.Find, {step}", call, look)
        program.ask(f"Selection.Find, {step} : réglages", read)

    def ask_which_changes(case, find, text):
        """Remplace un texte que les deux documents contiennent, et dit lequel a changé."""
        first.Saved = second.Saved = True
        program.ask(case, lambda: execute(find(), FindText=text))
        program.ask(f"{case} : enregistrés", lambda: [first.Saved, second.Saved])

    program.ask("sans document, Selection", lambda: application.Selection is not None)
    first = program.open(str(folder / "a.docx"), False, True)
    ask_for_numbers(program, "Application", application, ("Selection",))
    ask_for_numbers(program, "Selection", application.Selection, ("Find",))
    program.ask("Selection, document ouvert", lambda: application.Selection is not None, look)
    ask_after("neuf")
    others = {"MatchWholeWord": True, "Forward": False, "Format": True}
    set_find(application.Selection.Find, "{{nom}}", MatchCase=True, Wrap=FIND_CONTINUE, **others)
    ask_after("réglé")
    program.ask("Content.Find après Selection.Find", lambda: [first.Content.Find.Text, first.Content.Find.MatchCase])
    set_find(application.Selection.Find, "{{nom}}", MatchWholeWord=False, Forward=True, Format=False)
    find = application.Selection.Find
    ask_after("Execute(Replace=2)", lambda: replace_with(application.Selection.Find))
    find.Text = "{{absent}}"
    ask_after("Execute(Replace=2), repère absent", lambda: replace_with(application.Selection.Find))
    set_find(find, "{{absent}}", **others)
    ask_after("Execute(Replace=2), autres réglages", lambda: replace_with(application.Selection.Find))
    set_find(find, "{{absent}}", MatchWholeWord=False, Forward=True, Format=False)
    for wrap in (FIND_CONTINUE, FIND_ASK):
        for case, values in {"réglé": {}, "donné à Execute": {"Wrap": wrap}}.items():

            def read_wrap():
                """Valeur de `Wrap` avant un `Execute`, après lui, puis lue de nouveau."""
                one = application.Selection.Find
                one.Wrap = FIND_STOP if values else wrap
                before = one.Wrap
                replace_with(one, **values)
                return [before, one.Wrap, application.Selection.Find.Wrap]

            program.ask(f"Wrap={wrap} {case} : avant, après, puis relu", read_wrap)
    find.Wrap = FIND_CONTINUE
    ask_after("Execute en erreur", lambda: replace_with(application.Selection.Find, MatchCase="abc"))
    ask_after("ClearFormatting", lambda: application.Selection.Find.ClearFormatting())
    ask_after("Execute avec tous ses arguments", lambda: execute(application.Selection.Find, FindText="{{prenom}}"))
    execute(first.Content.Find, FindText="{{absent}}", ReplaceWith="Y", MatchCase=False)
    ask_after("après Content.Find.Execute")
    selection = application.Selection
    second = program.open(str(folder / "b.docx"), False, True)
    ask_after("autre document ouvert")
    ask_which_changes("Selection, autre document", lambda: application.Selection.Find, "Patient")
    ask_which_changes("Selection gardée, autre document", lambda: selection.Find, "{{telephone}}")
    ask_which_changes("Find gardé, autre document", lambda: find, "Clinique")
    first.Activate()
    ask_after("premier document activé")
    ask_which_changes("Selection, premier document activé", lambda: application.Selection.Find, "Patient")
    second.Close(0)
    ask_after("autre document fermé")
    program.close_all()
    program.ask("Selection gardée, document fermé", lambda: execute(selection.Find, FindText="{{absent}}"))
    program.ask("Find gardé, document fermé", lambda: execute(find, FindText="{{absent}}"))
    program.open(str(folder / "a.docx"), False, True)
    ask_after("document rouvert")
    program.close_all()
    hidden = program.open(str(folder / "a.docx"), False, True, *OPENINGS["~"])
    program.ask("document caché, Selection", lambda: application.Selection is not None)
    hidden.Activate()
    program.ask("document caché puis activé, Selection", lambda: application.Selection is not None)
    program.close_all()


def ask_to_go_back(program, folder):
    """Cherche par la sélection sans rien remplacer, puis revient au début par `HomeKey`."""
    application = program.application
    document = program.open(str(folder / "a.docx"), False, True)
    selection = application.Selection

    def go_back():
        """Ne rend pas la réponse de Word, un nombre de caractères que l'adaptateur COM ne connaît pas."""
        selection.HomeKey(STORY)

    ask_for_numbers(program, "Selection", selection, ("HomeKey",))
    for label, arguments in {
        "6": (6,),
        "6, 0": (6, 0),
        "6, 1": (6, 1),
        "6, omis": (6, OMITTED),
        "6, nul": (6, None),
        "6, vide": (6, EMPTY),
        "6, 'abc'": (6, "abc"),
        "6.4": (6.4,),
        "'6'": ("6",),
        "": (),
        "nul": (None,),
        "vide": (EMPTY,),
        "'abc'": ("abc",),
        "0": (0,),
        "5": (5,),
        "99": (99,),
    }.items():
        go_back()
        execute_only(selection.Find, FindText="{{nom}}", MatchCase=True)
        moves = []
        program.ask(
            f"HomeKey({label})",
            lambda: moves.append(selection.HomeKey(*arguments)),
            lambda: [*moves, *bounds(selection)],
        )

    def read():
        return read_find(selection.Find) | {"Found": selection.Find.Found}

    go_back()
    set_find(selection.Find, "{{nom}}", MatchCase=True, Wrap=FIND_CONTINUE)
    for step, act in {
        "HomeKey": go_back,
        "Execute()": lambda: execute_only(selection.Find),
        "Execute(ReplaceWith='X', Replace=0)": lambda: execute_only(selection.Find, ReplaceWith="X", Replace=0),
        "HomeKey de nouveau": go_back,
        "Execute(FindText='{{absent}}', Wrap=1)": lambda: execute_only(
            selection.Find, FindText="{{absent}}", Wrap=FIND_CONTINUE
        ),
    }.items():
        program.ask(f"recherche, {step}", act, lambda: bounds(selection))
        program.ask(f"recherche, {step} : réglages", read)
        program.ask(f"recherche, {step} : Saved", lambda: document.Saved)
    program.ask(
        "recherche, Execute(FindText='{{nom}}', ReplaceWith='X')",
        lambda: execute_only(selection.Find, FindText="{{nom}}", ReplaceWith="X"),
        lambda: [*bounds(selection), document.Saved],
    )
    program.close_all()


def ask_to_type(program, folder):
    """Cherche par la sélection, puis tape à la place du texte trouvé, selon la valeur que reçoit `TypeText`."""

    def ask(case, type_value):
        document = program.open(str(folder / "a.docx"), False, True)
        selection = program.application.Selection
        execute_only(selection.Find, FindText="{{nom}}", MatchCase=True)
        start = selection.Start if program.is_word else None

        def look():
            """Donne le texte tapé, ou sa longueur s'il est long, puis la sélection."""
            text = document.Range(start, selection.Start).Text or ""
            return [text if len(text) < 100 else len(text), *bounds(selection)]

        program.ask(f"TypeText({case})", lambda: type_value(selection), look)
        program.ask(f"TypeText({case}) : Saved", lambda: document.Saved)
        program.close_all()

    document = program.open(str(folder / "a.docx"), False, True)
    selection = program.application.Selection
    ask_for_numbers(program, "Selection", selection, ("TypeText",))
    execute_only(selection.Find, FindText="{{nom}}", MatchCase=True, Wrap=FIND_CONTINUE)
    selection.TypeText("Dupont")
    program.ask("TypeText, réglages de la recherche", lambda: read_find(selection.Find))
    program.ask("TypeText, Found", lambda: selection.Find.Found)
    document.Close(0)

    # Des valeurs envoyées telles quelles, comme VBScript et PowerShell.
    calls = {label: (value,) for label, value in VALUES.items()}
    calls |= {"": (), "omis": (OMITTED,), "'Lyon', 'Paris'": ("Lyon", "Paris")}
    # Une chaîne nulle : Delphi et VB6 donnent ainsi un texte vide. Sans référence, pywin32 en ferait « None ».
    calls["chaîne nulle, par référence"] = (win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, None),)
    for label, arguments in calls.items():
        ask(label, lambda selection: call_by_number(selection, TYPE_TEXT, *arguments))
    null = {0: raw_dates.Variant(type=pythoncom.VT_BSTR)}
    ask("chaîne nulle", lambda selection: raw_dates.call(selection, TYPE_TEXT, pythoncom.DISPATCH_METHOD, null, 0))
    # pywin32 change lui-même chaque valeur en texte, parce que Word décrit cet argument comme un texte.
    for value in (12, 8.5, True, None, "Lyon"):
        ask(f"Text={value!r}", lambda selection: selection.TypeText(Text=value))
    for length in (32767, 32768):
        ask(f"{length} caractères", lambda selection: selection.TypeText("x" * length))


def ask_to_type_everywhere(program, folder):
    """Tape à la place de chaque repère, et dit si Word rend le même document qu'en le remplaçant."""
    application, places = program.application, folder / "template-emplacements.docx"

    def fill(template, texts, write):
        document = program.open(str(template), False, True)
        for text in texts:
            write(document, text)
        path = folder / "rendu.docx"
        path.unlink(missing_ok=True)
        document.SaveAs2(str(path), DOCX)
        program.close_all()
        return content(path)

    def fill_by_typing(template, texts, typed):
        def type_at(_, text):
            application.Selection.HomeKey(STORY)
            while execute_only(application.Selection.Find, FindText=text, MatchCase=True):
                application.Selection.TypeText(typed)

        return fill(template, texts, type_at)

    def type_or_replace(template, texts, typed, value):
        yield fill_by_typing(template, texts, typed)
        yield fill(template, texts, lambda document, text: replace(document, text, value))

    def accepted(value):
        # Là où le service refuse cette valeur, Word fait parfois un document qu'il ne sait plus enregistrer.
        return [f"{{{{{place}}}}}" for place in describe(places) if value not in REFUSED_VALUES.get(place, ())]

    # Un nom est accepté partout, sauf là où le service refuse toute valeur.
    program.ask(
        "taper '' : document inchangé",
        lambda: fill_by_typing(places, accepted("Dupont"), "") == fill(places, (), None),
    )
    arabic = "{{droite_a_gauche}}"
    for typed, value in {"Dupont": "Dupont", "un\ndeux": "un^pdeux", "\n": "^p", "un\n\ndeux": "un^p^pdeux"}.items():
        for case, texts in {
            "droite_a_gauche": [arabic],
            "autres emplacements": [text for text in accepted(value) if text != arabic],
        }.items():
            program.ask(
                f"taper {typed!r}, {case} : même document",
                lambda: operator.eq(*type_or_replace(places, texts, typed, value)),
            )

    def paragraphs(parts):
        return re.findall(rb"<w:p[ >].*?</w:p>", parts["word/document.xml"])[-len(FORMATS) :]

    path = folder / "formats.docx"
    body = "".join(
        f"<w:p><w:r><w:rPr>{xml}</w:rPr><w:t>{{{{{number}}}}}</w:t></w:r></w:p>" for number, xml in enumerate(FORMATS)
    )
    styled = with_style((folder / "a.docx").read_bytes(), "character", "Arabe", "<w:rPr><w:rtl/></w:rPr>")
    path.write_bytes(with_body(styled, body))

    def find_differences():
        texts = [f"{{{{{number}}}}}" for number in range(len(FORMATS))]
        both = map(paragraphs, type_or_replace(path, texts, "Dupont", "Dupont"))
        return [xml for xml, one, other in zip(FORMATS, *both, strict=True) if one != other]

    program.ask("taper 'Dupont', mises en forme : autres documents", find_differences)


def ask_what_the_selection_finds(program, folder):
    """Suit la sélection d'un geste à l'autre, puis compte ce qu'elle trouve à chaque emplacement."""
    application, path = program.application, folder / "recherche.docx"

    def search(text, **arguments):
        return execute_only(application.Selection.Find, FindText=text, MatchCase=True, **arguments)

    def look():
        return bounds(application.Selection)

    def look_at_title():
        return [*look(), application.ActiveDocument.Content.Text.partition("\rClinique")[0]]

    def act(step, document):
        """Fait un geste d'une suite de SEARCHES ou de TYPINGS."""
        match step.split(" : "):
            case ["taper", text]:
                return application.Selection.TypeText(text)
            case ["ne rien taper"]:
                return application.Selection.TypeText("")
            case ["début"]:
                application.Selection.HomeKey(STORY)
            case ["enregistrer"]:
                document.SaveAs2(str(folder / "rendu.docx"), DOCX)
            case ["Content", text]:
                return replace(document, text, "Dupont")
            case ["Selection", text]:
                return execute(application.Selection.Find, FindText=text, ReplaceWith="Dupont")
            case ["sans la casse", text]:
                return execute_only(application.Selection.Find, FindText=text, MatchCase=False)
            case ["Wrap=1", text]:
                return search(text, Wrap=FIND_CONTINUE)
            case [text]:
                return search(text)

    title = "Compte rendu de consultation"
    template = (folder / "a.docx").read_bytes()
    path.write_bytes(
        damaged(template, "word/document.xml", lambda part: part.replace(title.encode(), SEARCH_TITLE.encode()))
    )
    program.open(str(path), False, True)
    program.ask("suite dans le titre", lambda: application.ActiveDocument.Paragraphs(1).Range.Text)
    program.close_all()
    sequences = {f"suite : {steps}": look for steps in SEARCHES}
    sequences |= {f"saisies : {steps}": look_at_title for steps in TYPINGS}
    for case, look_after in sequences.items():
        document, steps = program.open(str(path), False, True), case.partition(" : ")[2].split(" | ")
        program.ask(case, lambda: [act(step, document) for step in steps], look_after)
        program.close_all()

    def search_in(document):
        document.Activate()
        return search("{{nom}}")

    first, second = (program.open(str(folder / f"{name}.docx"), False, True) for name in "ab")
    order = first, second, first, second, second, second, first, first
    program.ask("suite dans deux documents", lambda: [search_in(document) for document in order])
    program.close_all()

    def count(text):
        """Cherche un texte depuis le début, jusqu'à ne plus le trouver. S'arrête à dix fois."""
        application.Selection.HomeKey(STORY)
        return len(list(itertools.takewhile(bool, (search(text) for _ in range(10)))))

    places = [f"{{{{{place}}}}}" for place in describe(folder / "template-emplacements.docx")]
    for name, texts in {"template-emplacements.docx": places, "template-limites.docx": ["{{nom}}"]}.items():
        program.open(str(folder / name), False, True)
        for text in texts:
            program.ask(f"trouvés dans {name} : {text}", functools.partial(count, text), look)
        program.close_all()


def ask_where_others_replace(program, folder):
    """Remplace dans tout un document sans employer `Content`, et dit si Word rend le même document qu'avec lui."""

    def replace_from(start):
        return lambda document, text, wrap: execute(
            start(document).Find, FindText=text, Wrap=wrap, ReplaceWith="Dupont"
        )

    def replace_like_a_macro(document, text, wrap):
        """Règle d'abord la recherche, comme l'enregistreur de macros de Word, puis en lit le résultat."""
        find = program.application.Selection.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        set_find(find, text, Forward=True, Wrap=wrap, Format=False, MatchCase=True, MatchWholeWord=False)
        replace_with(find)
        return find.Found

    def save(start, template, texts, wrap, name, replace_in):
        path = folder / f"{name}.docx"
        path.unlink(missing_ok=True)
        document = start(str(folder / template))
        found = [replace_in(document, text, wrap) for text in texts]
        document.SaveAs2(str(path), DOCX)
        program.close_all()
        return found

    def is_same():
        return content(folder / "autrement.docx") == content(folder / "par-contenu.docx")

    others = {
        "Range().Find": replace_from(lambda document: document.Range()),
        "Selection.Find": replace_from(lambda _: program.application.Selection),
        "Macro": replace_like_a_macro,
    }
    places = [f"{{{{{place}}}}}" for place in describe(folder / "template-emplacements.docx")]
    templates = {
        "template.docx": ["{{nom}}"],
        "template-limites.docx": ["{{nom}}"],
        "template-emplacements.docx": places,
    }
    starts = {"": lambda path: program.open(path, False, True), ", nouveau document": program.add}
    for (template, texts), (kind, start), wrap in itertools.product(
        templates.items(), starts.items(), (FIND_STOP, FIND_CONTINUE)
    ):
        fill = functools.partial(save, start, template, texts, wrap)
        usual = fill("par-contenu", replace_from(lambda document: document.Content))
        for name, replace_in in others.items():

            def compare():
                found = fill("autrement", replace_in)
                return [text for text, one, other in zip(texts, usual, found, strict=True) if one != other]

            program.ask(f"{name} dans {template}{kind}, Wrap={wrap} : autres réponses", compare, is_same)


def ask_about_save(program, folder):
    """Enregistre par `Save`, selon le fichier et selon ce qui a été fait depuis l'ouverture."""
    path = folder / "save.docx"

    def identify(path):
        """Donne ce qui change quand un fichier est récrit : sa date, ou son numéro s'il a été remplacé aussitôt."""
        state = path.stat()
        return state.st_ino, state.st_mtime_ns

    def ask(case, document, path=path):
        """Dit si `Save` a récrit le fichier, ce que sont ensuite les propriétés, puis les fenêtres ouvertes."""
        before = identify(path)
        program.titles.clear()

        def save():
            document.Save()
            return {"récrit": identify(path) != before} | read_properties(document, folder)

        program.ask(f"Save, {case}", save, lambda: [*program.titles])

    def open_new(read_only=False, mode=stat.S_IWRITE, name=str(path)):
        program.close_all()
        if path.exists():
            path.chmod(stat.S_IWRITE)
        shutil.copyfile(folder / "a.docx", path)
        path.chmod(mode)
        return program.open(name, False, read_only)

    document = open_new()
    ask_for_numbers(program, "Document", document, ("Save",))
    ask("sans changement", document)
    replace(document, "{{nom}}", "Dupont")
    ask("après un remplacement", document)
    ask("de nouveau", document)
    replace(document, "Dupont", "Martin")
    document.Saved = True
    ask("après un remplacement et Saved = True", document)
    document.Saved = False
    ask("après Saved = False", document)
    replace(document, "Martin", "Durand")
    document.SaveAs2(str(folder / "rendu"), PDF)
    ask("après un remplacement et un PDF", document)
    document.SaveAs2(str(folder / "save-2"), DOCX)
    replace(document, "{{prenom}}", "Marie")
    ask("après SaveAs2 et un remplacement, ancien fichier", document)
    replace(document, "{{telephone}}", "0612345678")
    ask("après SaveAs2 et un remplacement, nouveau fichier", document, folder / "save-2.docx")
    ask("ouvert en lecture seule", open_new(read_only=True))
    document = open_new(read_only=True)
    replace(document, "{{nom}}", "Dupont")
    ask("ouvert en lecture seule, après un remplacement", document)
    document.Saved = True
    ask("ouvert en lecture seule, après Saved = True", document)
    document = open_new(mode=stat.S_IREAD)
    replace(document, "{{nom}}", "Dupont")
    ask("fichier en lecture seule, après un remplacement", document)
    for read_only in (False, True):
        document = open_new(read_only, name=through_network(path))
        replace(document, "{{nom}}", "Dupont")
        ask(f"fichier d'un partage, ReadOnly={read_only}, après un remplacement", document)
    program.close_all()
    program.ask("Save, document fermé", lambda: document.Save())
    document = open_new()
    replace(document, "{{nom}}", "Dupont")
    document.Save()
    program.close_all()
    saved = read_parts(path)
    # Word note dans le DOCX produit que le modèle a été ouvert en lecture seule : ici, aucun des deux ne l'est.
    usual = fill_and_save(open_new(), folder / "save-3.docx")
    program.ask("Save, même document que SaveAs2", lambda: saved == usual)


def ask_to_leave_otherwise(program, folder):
    """Ferme et quitte sans argument, selon `Saved`, puis quitte avec d'autres arguments."""
    # `ask_to_leave` démarre ses propres Word, et attend qu'il n'en reste aucun.
    program.quit()
    departures = (
        (True, "remplacé", "Saved = True"),
        (True, "Saved = False"),
        (True, "remplacé", "Saved = False"),
        (False, "remplacé", "Saved = True"),
        (False, "Saved = False"),
    )
    ask_to_leave(program.name, folder, folder / "a.docx", program.titles, departures)
    for arguments in ((0,), (0, 0), (0, 1, False), (0, 2, True)):
        other = Program(program.name)
        replace(other.open(str(folder / "a.docx"), False, True), "{{nom}}", "Dupont")
        program.ask(f"Quit{arguments}", lambda: other.application.Quit(*arguments), wait_for_word_to_end)


def ask_about_arguments(program, folder):
    """Donne aux méthodes les arguments d'autres applications clientes, et dit si le document produit change."""
    template = folder / "a.docx"
    for label in ("omis", "vide", "nul", "0", "1", "2", "2.0", "12", "True", "False", "'abc'"):
        for name, position in {"OriginalFormat": 1, "RouteDocument": 2}.items():
            document = program.open(str(template), False, True)
            replace(document, "{{nom}}", "Dupont")
            arguments = [0, *[OMITTED] * (position - 1), VALUES[label]]
            program.ask(f"Close(0), {name} : {label}", lambda: document.Close(*arguments))
            program.close_all()

    for extension, file_format in (("docx", DOCX), ("pdf", PDF)):

        def fill(*arguments, method="SaveAs2"):
            document, path = program.open(str(template), False, True), folder / f"arguments.{extension}"
            return fill_and_save(document, path, *arguments, method=method, file_format=file_format)

        usual = fill()
        for method in ("SaveAs2", "SaveAs"):
            for label in ("omis", "True", "False", "0", "1", "-1"):
                call = functools.partial(fill, False, "", VALUES[label], method=method)
                program.ask(f"{method}, {extension}, AddToRecentFiles : {label}", lambda: call() == usual)

    titled, pdf = folder / "titre.docx", folder / "titre.pdf"
    titled.write_bytes(with_properties(template.read_bytes(), *CORE_PROPERTIES))
    document = program.open(str(titled), False, True)

    def ask_for_pdf(case, export):
        """Fait un PDF, et dit quelles propriétés du document il garde."""
        pdf.unlink(missing_ok=True)
        program.ask(
            f"PDF par {case}", export, lambda: [text for text in CORE_PROPERTIES if text.encode() in pdf.read_bytes()]
        )

    ask_for_pdf("SaveAs2", lambda: document.SaveAs2(str(pdf), PDF))
    for value in (True, False):
        arguments = str(pdf), PDF, *(EXPORT | {"IncludeDocProps": value}).values()
        export = functools.partial(document.ExportAsFixedFormat, *arguments)
        ask_for_pdf(f"ExportAsFixedFormat, IncludeDocProps={value}", export)
    program.close_all()


def ask_about_compatibility(program, folder):
    """Enregistre des modèles de chaque mode de compatibilité dans tous les modes, et dit si le DOCX produit change."""
    template, target = folder / "a.docx", folder / "arguments.docx"
    # Un modèle qui ne dit pas son mode a celui de Word 2007, soit 12.
    sources = {"aucun": template}
    for mode in (11, 12, 14, 15):
        sources[mode] = folder / f"mode-{mode}.docx"
        sources[mode].write_bytes(with_compatibility_mode(template.read_bytes(), mode))
    for own_mode, source in sources.items():

        def fill(*arguments, file_format=DOCX):
            return fill_and_save(program.open(str(source), False, True), target, *arguments, file_format=file_format)

        usual = fill()
        for file_format in (DOCX, DEFAULT_FORMAT):
            for mode in (0, 11, 12, 14, 15, 65535):
                call = functools.partial(fill, *[OMITTED] * 14, mode, file_format=file_format)
                case = f"modèle de mode {own_mode}, format {file_format}, CompatibilityMode : {mode}"
                program.ask(case, lambda: call() == usual)


def make_dotx(docx):
    """Écrit à côté d'un DOCX le DOTX de même contenu."""
    dotx = docx.with_suffix(".dotx")
    dotx.write_bytes(as_kind(docx.read_bytes(), "dotx"))
    return dotx


def without_number(document):
    """Donne le nom d'un document, ou « Document » pour « Document1 » : le numéro dépend des questions d'avant."""
    return document.Name.rstrip("0123456789")


def read_main_type(path):
    """Dit si un fichier est un document ou un modèle."""
    with zipfile.ZipFile(path) as package:
        return re.search(rb"(\w+)\.main\+xml", package.read("[Content_Types].xml"))[1].decode()


def ask_to_add(program, folder):
    """Crée un document d'après un modèle, avec chaque nom et chaque valeur des autres arguments."""
    application, docx = program.application, folder / "a.docx"
    dotx = make_dotx(docx)
    ask_for_numbers(program, "Documents", application.Documents, ("Add",))

    def ask(label, name):
        program.ask(f"Documents.Add, {label}", lambda: read_properties(program.add(name), folder))
        program.close_all()

    files = {"DOTX": dotx, "DOCX": docx, "fichier absent": folder / "absent.dotx", "dossier": folder}
    with network_drive(Path(folder.anchor)):
        for label, name in {
            **name_each_way(files | {"dossier absent": folder / "absent" / "a.dotx"}),
            "DOTX, barres obliques": dotx.as_posix(),
            "DOTX, chemin avec ..": rf"{folder}\autre\..\a.dotx",
            "DOTX, suivi d'une espace": f"{dotx} ",
            "lecteur absent": "Q:\\a.dotx",
            "partage absent": r"\\localhost\absent\a.dotx",
            **{f"nom : {label}": VALUES[label] for label in ("vide", "nul", "12")},
        }.items():
            ask(label, name)
        with denied(dotx, "(RD)"):
            for label, name in name_each_way({"lecture interdite": dotx}).items():
                ask(label, name)
        with locked(dotx):
            for label, name in name_each_way({"fichier verrouillé": dotx}).items():
                ask(label, name)

    def create(*arguments):
        """Dit si le nouveau document devient le document actif, à la place d'un autre."""
        program.open(str(folder / "b.docx"), False, True)
        new = program.add(str(dotx), *arguments)
        return [without_number(new), application.ActiveDocument.Name == new.Name]

    for position, name in enumerate(("NewTemplate", "DocumentType", "Visible")):
        for label in ("omis", "vide", "nul", "0", "1", "2", "-1", "True", "False", "'abc'"):
            # Avec ce type, Word donne un objet qui n'est pas un document.
            if (name, label) != ("DocumentType", "2"):
                arguments = *[OMITTED] * position, VALUES[label]
                program.ask(f"Documents.Add, {name} : {label}", lambda: create(*arguments))
                program.close_all()

    for label, arguments in {
        "sans argument": (),
        "nom vide": ("",),
        "nom omis": (OMITTED,),
        "nom entre guillemets": (f'"{dotx}"',),
        "nom sans extension": (str(folder / "a"),),
        "nom sans dossier": ("a.dotx",),
    }.items():
        program.ask(f"Documents.Add, {label}", lambda: without_number(program.add(*arguments)))
        program.close_all()
    program.open(str(dotx), False, True)
    program.ask("Documents.Add, DOTX déjà ouvert", lambda: without_number(program.add(str(dotx))))


def ask_about_new_documents(program, folder):
    """Suit un document créé par `Documents.Add` d'un enregistrement à l'autre, puis l'enregistre dans son modèle."""
    application, docx, target = program.application, folder / "a.docx", folder / "nouveau"
    documents, dotx = application.Documents, make_dotx(docx)

    def ask(case, call, look=None):
        program.ask(f"Documents.Add, {case}", call, look)

    new = program.add(str(dotx))
    ask("puis ActiveDocument", lambda: application.ActiveDocument.Name)
    ask("puis Documents(nom)", lambda: documents(new.Name).Name)
    ask("puis Close()", lambda: new.Close())
    program.add(str(dotx), False, 0, False)
    ask("avec Visible=False, puis ActiveDocument", lambda: application.ActiveDocument.Name)
    program.close_all()
    new = program.add(str(dotx))
    replace(new, "{{nom}}", "Dupont")
    ask("puis un remplacement", lambda: read_properties(new, folder))
    program.close_all()

    saves = {"SaveAs2": (DOCX,), "SaveAs2 en PDF": (PDF,), "ExportAsFixedFormat": (PDF, *EXPORT.values())}
    for save, arguments in saves.items():
        new = program.add(str(dotx))
        replace(new, "{{nom}}", "Dupont")
        getattr(new, save.split()[0])(str(target), *arguments)
        ask(f"puis {save}", lambda: read_properties(new, folder))
        if save != "SaveAs2":
            ask(f"puis {save}, Documents('')", lambda: documents("").Name)
            new.SaveAs2(str(target), DOCX)
            ask(f"puis {save}, puis un DOCX", lambda: read_properties(new, folder))
        replace(new, "{{prenom}}", "Zoé")
        ask(f"puis {save}, un remplacement et Save", lambda: new.Save())
        program.close_all()
    for case, arguments in {"sans format": (), "au format 16": (DEFAULT_FORMAT,)}.items():
        new, path = program.add(str(dotx)), folder / f"{case}.docx"
        ask(f"puis SaveAs2 {case}", lambda: new.SaveAs2(str(path), *arguments), lambda: read_main_type(path))
        program.close_all()

    kept, other = dotx.read_bytes(), program.open(str(folder / "b.docx"), False, True)
    new = program.add(str(dotx))
    ask("avec un autre document, parcours", lambda: [document.Name for document in documents])
    for case, document in {
        "nouveau document": new,
        "autre document": other,
        "nouveau document déjà enregistré ailleurs": new,
    }.items():
        if "ailleurs" in case:
            new.SaveAs2(str(target), DOCX)
        for save, arguments in saves.items():
            write = functools.partial(getattr(document, save.split()[0]), str(dotx), *arguments)
            ask(f"{case} dans le DOTX, {save}", write)
    ask("DOTX inchangé", lambda: dotx.read_bytes() == kept)
    new.Close(0)
    ask("autre document dans le DOTX, une fois le nouveau fermé", lambda: other.SaveAs2(str(dotx), DOCX))
    program.close_all()
    # Un modèle à part : les sujets qui suivent se servent de `a.docx`.
    template = shutil.copyfile(docx, folder / "modele.docx")
    new = program.add(str(template))
    ask("nouveau document dans le DOCX donné comme modèle", lambda: new.SaveAs2(str(template), DOCX))


def ask_about_kinds(program, folder):
    """Donne un DOCX, un DOTX, un DOCM, un DOTM et un `.doc` sous chaque extension, puis enregistre un DOTX ouvert."""
    docx, broken = folder / "a.docx", folder / "abîmé.dotx"
    ways, dotx = {"Open": program.open, "Add": program.add}, make_dotx(docx)
    kinds = {"docx": docx.read_bytes()} | {kind: as_kind(docx.read_bytes(), kind) for kind in ("dotx", "docm", "dotm")}
    kinds["doc"] = old_doc("Bonjour {{nom}}\r")
    for kind, template in kinds.items():
        for extension in (*kinds, "tmp"):
            path = folder / f"{kind}.{extension}"
            path.write_bytes(template)
            for method, start in ways.items():
                case = f"Documents.{method}, {kind.upper()} nommé en .{extension}"
                program.ask(case, lambda: without_number(start(str(path))))
                program.close_all()
    broken.write_bytes(b"pas un zip")
    for method, start in ways.items():
        program.ask(f"Documents.{method}, DOTX abîmé", lambda: start(str(broken)).Name)

    document, saved = program.open(str(dotx), False, True), folder / "nouveau.docx"
    save = functools.partial(document.SaveAs2, str(saved), DEFAULT_FORMAT)
    program.ask("DOTX ouvert, SaveAs2, format 16", save, lambda: read_main_type(saved))
    program.close_all()
    document = program.open(str(dotx), False, False)
    save = functools.partial(document.SaveAs2, str(dotx), DOCX)
    program.ask("DOTX ouvert, SaveAs2 dans son fichier, format 12", save, lambda: read_main_type(dotx))
    program.close_all()
    make_dotx(docx)
    document = program.open(str(dotx), False, False)
    program.ask("DOTX ouvert", lambda: read_properties(document, folder))
    for case, path, save in (
        ("Save", dotx, lambda: document.Save()),
        ("SaveAs2 sans format", folder / "sans-format.dotx", lambda: document.SaveAs2(str(folder / "sans-format"))),
        ("SaveAs2, format 12", saved, lambda: document.SaveAs2(str(saved), DOCX)),
        ("SaveAs2 sans format, ensuite", saved, lambda: document.SaveAs2(str(saved))),
        ("Save, ensuite", saved, lambda: document.Save()),
    ):
        # Sinon, `Save` n'écrirait rien.
        document.Saved = False
        program.ask(f"DOTX ouvert, {case}", save, lambda: read_main_type(path))


def read_format(path):
    """Dit dans quel format est un fichier, d'après ses premiers octets."""
    starts = {b"\xd0\xcf\x11\xe0": "ancien format", b"PK\x03\x04": "DOCX", b"%PDF": "PDF"}
    return starts.get(path.read_bytes()[:4], "autre")


def ask_about_old_format(program, folder):
    """Ouvre un `.doc`, puis un DOCX nommé en `.doc`, comme ceux que rend le service, et les enregistre."""
    ask_to_save_a_doc(program, folder, "DOC", old_doc("Bonjour {{nom}}\r"))
    ask_to_save_a_doc(program, folder, "DOCX nommé en .doc", (folder / "a.docx").read_bytes())


def ask_to_save_a_doc(program, folder, kind, original_bytes):
    """Remplit ce fichier, puis l'enregistre par chaque méthode, sous d'autres noms et dans le fichier ouvert."""
    original, target = folder / "ancien.doc", folder / "rendu"
    formats = {f"format {number}": (number,) for number in (0, DOCX, DEFAULT_FORMAT, PDF)}
    export = (PDF, *EXPORT.values())

    def open_filled(read_only=False):
        program.close_all()
        for path in (original, *folder.glob("rendu*")):
            path.unlink(missing_ok=True)
        original.write_bytes(original_bytes)
        document = program.open(str(original), False, read_only)
        replace(document, "{{nom}}", "Dupont")
        return document

    def look():
        """Donne le format de chaque fichier produit, puis celui du fichier ouvert, et dit s'il a changé."""
        rendered = {path.name: read_format(path) for path in sorted(folder.glob("rendu*"))}
        return [rendered, read_format(original), original.read_bytes() != original_bytes]

    def ask(case, call, *arguments):
        program.ask(f"{kind} ouvert, {case}", functools.partial(call, *arguments), look)

    document = open_filled()
    ask("puis un remplacement", read_properties, document, folder)
    ask("Save", document.Save)
    ask("Save, de nouveau", document.Save)
    document = open_filled()
    document.Saved = True
    ask("Saved = True, puis Save", document.Save)
    ask("en lecture seule, Save", open_filled(read_only=True).Save)
    for case, file_format in {"sans format": (), **formats}.items():
        for extension in ("", ".docx", ".doc"):
            name = f"{target}{extension}"
            ask(f"SaveAs2, {case}, nom rendu{extension}", open_filled().SaveAs2, name, *file_format)
        ask(f"SaveAs2, {case}, dans son fichier", open_filled().SaveAs2, str(original), *file_format)
        ask(f"SaveAs2, {case}, nom omis", open_filled().SaveAs2, OMITTED, *file_format)
    ask("SaveAs, sans format, nom rendu.doc", open_filled().SaveAs, f"{target}.doc")
    ask("ExportAsFixedFormat, nom rendu", open_filled().ExportAsFixedFormat, str(target), *export)
    ask("ExportAsFixedFormat, dans son fichier", open_filled().ExportAsFixedFormat, str(original), *export)

    for case, file_format in {"un DOCX": DOCX, "un PDF": PDF}.items():
        document = open_filled()
        document.SaveAs2(str(target), file_format)
        ask(f"puis {case}", read_properties, document, folder)
        document.Saved = False
        ask(f"puis {case}, puis Save", document.Save)
        document = open_filled()
        document.SaveAs2(str(target), file_format)
        ask(f"puis {case}, puis SaveAs2 sans format", document.SaveAs2, f"{target}-2")


def ask_what_changes(program, folder):
    """Dit ce que Word change dans un document créé ou ouvert d'après un modèle : parties, champs et propriétés."""
    documents, saved = program.application.Documents, folder / "rempli.docx"
    ways = tuple(itertools.product((".dotx", ".docx"), ("Add", "Open")))

    def fill(method, source):
        return fill_and_save(getattr(documents, method)(str(source)), saved)

    for docx in (folder / "a.docx", folder / "template-emplacements.docx"):
        make_dotx(docx)
        usual = fill("Open", docx)
        for extension, method in ways[:-1]:
            source = docx.with_suffix(extension)

            def compare():
                filled = fill(method, source)
                return sorted(part for part in usual.keys() | filled.keys() if usual.get(part) != filled.get(part))

            program.ask(f"{source.name} par {method}, rempli : parties autres que celles du DOCX ouvert", compare)

    template = (folder / "a.docx").read_bytes()
    here = '<w:p><w:bookmarkStart w:id="9" w:name="ici"/><w:r><w:t>Ici</w:t></w:r><w:bookmarkEnd w:id="9"/></w:p>'
    for group, codes in {"champs": FIELDS, "dates": DATES}.items():
        source, with_fields = folder / f"{group}.docx", with_body(template, here)
        names = {code: code.split()[0] for code in codes}
        for place, add in FIELD_PLACES.items():
            results = {code: f"<w:r><w:t>[{place}, {name}]</w:t></w:r>" for code, name in names.items()}
            fields = (f"<w:p>{field(f' {code} ', result=result)}</w:p>" for code, result in results.items())
            with_fields = add(with_fields, "".join(fields))
        source.write_bytes(with_fields)
        make_dotx(source)
        for extension, method in ways:

            def find_changes():
                fill(method, source.with_suffix(extension))
                shown = {*itertools.chain(*read_texts(saved).values())}
                return {
                    place: [name for name in names.values() if f"[{place}, {name}]" not in shown]
                    for place in FIELD_PLACES
                }

            program.ask(f"{group}{extension} par {method} : champs mis à jour", find_changes)

    source, pdf = folder / "titre.docx", folder / "titre.pdf"
    source.write_bytes(with_properties(template, *CORE_PROPERTIES))
    make_dotx(source)
    for extension, method in ways:

        def read_kept():
            document = getattr(documents, method)(str(source.with_suffix(extension)))
            document.SaveAs2(str(pdf), PDF)
            document.SaveAs2(str(saved), DOCX)
            document.Close(0)
            with zipfile.ZipFile(saved) as package:
                files = {"DOCX": package.read("docProps/core.xml"), "PDF": pdf.read_bytes()}
            return {name: [text for text in CORE_PROPERTIES if text.encode() in read] for name, read in files.items()}

        program.ask(f"titre{extension} par {method} : propriétés gardées", read_kept)


def ask_after_close(program, folder):
    """Emploie un document déjà fermé."""
    document = program.open(str(folder / "a.docx"), False, True)
    calls = {
        **{f"Document.{name}": functools.partial(getattr, document, name) for name in PROPERTIES},
        "Document.Saved = True": lambda: setattr(document, "Saved", True),
        "Document.Activate": lambda: document.Activate(),
    }
    document.Close(0)
    for case, call in calls.items():
        program.ask(f"après Close, {case}", call)


def ask_after_quit(program, folder):
    """Emploie des objets dont le programme est déjà quitté."""
    application, document = program.application, program.open(str(folder / "a.docx"), False, True)
    documents, selection = application.Documents, application.Selection
    application.Quit(0)
    # D'ici là, Word répond encore un instant, puis avec un autre code.
    wait_for_word_to_end()
    # Par leur numéro : pywin32 ne peut plus demander à Word celui d'un nom.
    for case, (thing, *member) in {
        "Application.Version": (application, 24),
        "Application.ActiveDocument": (application, 3),
        "Documents.Count": (documents, 2),
        "Documents(1)": (documents, 0, 1),
        "Document.Name": (document, 0),
        "Document.Range": (document, 2000),
        "Selection.Find": (selection, 262),
    }.items():
        call = functools.partial(call_by_number, thing, *member)
        program.ask(f"une fois Word arrêté, {case}", call)


SUBJECTS = {
    "sans-document": ask_without_document,
    "actif": ask_which_is_active,
    "premier-plan": ask_to_come_to_front,
    "documents": ask_for_a_document,
    "proprietes": ask_about_state,
    "range": ask_about_range,
    "selection": ask_about_selection,
    "debut": ask_to_go_back,
    "recherche": ask_what_the_selection_finds,
    "saisie": ask_to_type,
    "saisie-partout": ask_to_type_everywhere,
    "emplacements": ask_where_others_replace,
    "save": ask_about_save,
    "fermer": ask_to_leave_otherwise,
    "arguments": ask_about_arguments,
    "compatibilite": ask_about_compatibility,
    "add": ask_to_add,
    "nouveau": ask_about_new_documents,
    "sortes": ask_about_kinds,
    "ancien-format": ask_about_old_format,
    "changements": ask_what_changes,
    "apres-close": ask_after_close,
    "apres-quit": ask_after_quit,
}


def main(name, fixtures, *subjects):
    if name == WORD:
        refuse_if_named_word()
    folder, titles = Path(fixtures).resolve(), []
    (folder / "autre").mkdir(exist_ok=True)
    for one in ("a", "b", "c", "d", "autre/a"):
        shutil.copyfile(folder / "template.docx", folder / f"{one}.docx")
    threading.Thread(target=cancel_windows, args=(titles,), daemon=True).start()
    for subject in subjects or SUBJECTS:
        program = Program(name, titles)
        try:
            SUBJECTS[subject](program, folder)
        finally:
            program.quit()


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
