"""Relève dans Word la vie de ses objets : démarrage, ouverture, enregistrement, propriétés d'un `Find`, appels mal
formés, objets gardés trop longtemps, fermeture.

Usage : python probe_objects.py DOSSIER_DES_MODELES
Écrit une ligne JSON par cas, comme probe_word.py, qu'il complète pour l'adaptateur COM.
"""

import os
import re
import secrets
import shutil
import subprocess
import sys
import threading
import time
from pathlib import Path

import pythoncom
import win32api
import win32com.client
import win32con
import win32file
import win32gui
import win32process
from check_same import content
from probe_word import DOCX, ENGLISH, EXECUTE, OMITTED, OPTIONS, PDF, REPLACE_ALL, execute, replace, report
from win32com.shell import shell, shellcon

TOO_LONG = "x" * 256
# D'autres programmes, qui ne quittent que le Word qu'ils ont eux-mêmes démarré.
PYTHON = """
import sys, win32com.client
word = getattr(win32com.client, sys.argv[1])("Word.Application")
count = word.Documents.Count
print(count)
if not count:
    word.Quit(0)
"""
VBSCRIPT = """
Set word = CreateObject("Word.Application")
count = word.Documents.Count
WScript.Echo count
If count = 0 Then word.Quit 0
"""
POWERSHELL = """
$word = New-Object -ComObject Word.Application
$count = $word.Documents.Count
$count
if (!$count) { $word.Quit([ref]0) }
"""
# Arguments de `Documents.Open` après `FileName`, avec des valeurs qui ne devraient pas changer le document.
OPEN = {
    "ConfirmConversions": (False,),
    "ReadOnly": (True, False),
    "AddToRecentFiles": (True, False),
    "PasswordDocument": ("",),
    "PasswordTemplate": ("",),
    "Revert": (False, True),
    "WritePasswordDocument": ("",),
    "WritePasswordTemplate": ("",),
    "Format": (0,),
    "Encoding": (0,),
    "Visible": (True, False),
    "OpenAndRepair": (False,),
    "DocumentDirection": (0,),
    "NoEncodingDialog": (True, False),
    "XMLTransform": ("",),
}
FIND_PROPERTIES = ["Text", *(name for name in EXECUTE if name not in ("FindText", "ReplaceWith", "Replace"))]


def cancel_windows(titles):
    """Annule les fenêtres que Word ouvre, et note leur titre. Sans cela, l'appel qui les ouvre ne finirait pas."""

    def look(window, _):
        if win32gui.IsWindowVisible(window) and win32gui.GetClassName(window) in ("#32770", "NUIDialog"):
            _, number = win32process.GetWindowThreadProcessId(window)
            process = win32api.OpenProcess(win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ, False, number)
            if win32process.GetModuleFileNameEx(process, 0).upper().endswith("WINWORD.EXE"):
                titles.append(win32gui.GetWindowText(window))
                win32gui.PostMessage(window, win32con.WM_CLOSE, 0, 0)

    while True:
        win32gui.EnumWindows(look, None)
        time.sleep(0.5)


def count_words():
    command = ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"]
    return subprocess.run(command, capture_output=True, check=True).stdout.count(b"WINWORD.EXE")


def start_word():
    word = win32com.client.DispatchEx("Word.Application")
    word.DisplayAlerts = 0
    return word


def quit_word(word):
    """Quitte Word sans rien enregistrer, s'il ne l'est pas déjà."""
    try:
        word.Quit(0)
    except pythoncom.com_error:
        pass


def open_template(word, path):
    """Ouvre un modèle comme l'application cliente."""
    return word.Documents.Open(str(path), False, True)


def probe_instances(fixtures):
    """Dit quand deux demandes d'`Application` donnent le même Word."""
    script = fixtures / "autre-programme.vbs"
    script.write_text(VBSCRIPT)
    others = {
        "Dispatch": (sys.executable, "-c", PYTHON, "Dispatch"),
        "DispatchEx": (sys.executable, "-c", PYTHON, "DispatchEx"),
        "CreateObject de VBScript": ("cscript", "//nologo", script),
        "New-Object de PowerShell": ("powershell", "-NoProfile", "-Command", POWERSHELL),
    }

    def documents_seen_by(command):
        return int(subprocess.run(command, capture_output=True, check=True, timeout=60).stdout)

    first = win32com.client.Dispatch("Word.Application")
    try:
        first.DisplayAlerts = 0
        for moment in ("sans document", "avec un document"):
            for function in ("Dispatch", "DispatchEx"):
                second = getattr(win32com.client, function)("Word.Application")
                same = second._oleobj_ == first._oleobj_
                report(f"{function} deux fois, {moment} : même Word, nombre de Word", lambda: [same, count_words()])
                if not same:
                    second.Quit(0)
            first.Documents.Add()
        for name, command in others.items():
            report(f"{name} dans un autre programme : documents vus", lambda: documents_seen_by(command))
    finally:
        first.Quit(0)


def differences(first, second):
    """Renvoie, pour chaque partie différente de deux DOCX, les balises qui ne sont que dans l'une, avec leur texte."""

    def tags(parts, name):
        return set(re.findall("<[^>]*>[^<]*", parts.get(name, b"").decode(errors="replace")))

    names = sorted(name for name in first.keys() | second.keys() if first.get(name) != second.get(name))
    return {name: sorted(tags(first, name) ^ tags(second, name)) for name in names}


def probe_opening(word, fixtures):
    """Ouvre le même modèle de plusieurs façons."""
    template = fixtures / "template-limites.docx"

    def fill(document):
        """Remplit un document, le ferme et renvoie le contenu du DOCX enregistré."""
        path = fixtures / f"rempli-{secrets.token_hex(8)}.docx"
        replace(document, "{{nom}}", "Dupont")
        document.SaveAs2(str(path), DOCX)
        document.Close(0)
        return content(path)

    expected = fill(open_template(word, template))

    def compare(document):
        """Dit si le document est en lecture seule, et ce qui le distingue de celui de l'application cliente."""
        return [document.ReadOnly, differences(fill(document), expected)]

    report("Open, comme l'application cliente", lambda: compare(open_template(word, template)))
    report("Open, FileName seul", lambda: compare(word.Documents.Open(str(template))))
    for number, (name, values) in enumerate(OPEN.items()):
        for value in values:
            arguments = [str(template), *[OMITTED] * number, value]
            report(f"Open, FileName et {name}={value!r}", lambda: compare(word.Documents.Open(*arguments)))
    slashes = str(template).replace("\\", "/")
    report("Open, chemin avec des barres obliques", lambda: compare(open_template(word, slashes)))
    report("Open, nom sans extension", lambda: open_template(word, template.with_suffix("")).Name)
    report("Open, dossier", lambda: open_template(word, fixtures).Name)
    report("Open, nom vide", lambda: open_template(word, ""))
    report("Open, sans argument", lambda: word.Documents.Open().Name)
    handle = win32file.CreateFile(str(template), win32con.GENERIC_READ, 0, None, win32con.OPEN_EXISTING, 0, None)
    report("Open, fichier verrouillé par un autre programme", lambda: open_template(word, template).Name)
    handle.Close()


def probe_open_files(word, fixtures):
    """Ouvre ou enregistre un fichier qui est déjà ouvert."""
    template = fixtures / "template-limites.docx"
    pdf, docx = str(fixtures / "autre-nom.pdf"), str(fixtures / "autre-nom.docx")
    first = open_template(word, template)
    replace(first, "{{nom}}", "Dupont")

    def open_again(path, read_only=True):
        document = word.Documents.Open(str(path), False, read_only)
        return [document._oleobj_ == first._oleobj_, document.ReadOnly, word.Documents.Count]

    def name_after(save, *arguments):
        save(*arguments)
        return first.Name

    report("fichier déjà ouvert : même document, lecture seule, nombre", lambda: open_again(template))
    report("fichier déjà ouvert, en majuscules, ReadOnly=False", lambda: open_again(str(template).upper(), False))
    report("nom du document après ExportAsFixedFormat", lambda: name_after(first.ExportAsFixedFormat, pdf, PDF))
    report("nom du document après SaveAs2 en PDF", lambda: name_after(first.SaveAs2, pdf, PDF))
    report("nom du document après SaveAs2 en DOCX", lambda: name_after(first.SaveAs2, docx, DOCX))
    report("SaveAs2, puis Open du DOCX enregistré", lambda: open_again(docx))
    report("SaveAs2, puis Open du modèle", lambda: open_again(template))
    while word.Documents.Count:
        word.Documents(1).Close(0)
    for read_only in (True, False):
        document = word.Documents.Open(docx, False, read_only)
        report(f"SaveAs2 sur le fichier ouvert, ReadOnly={read_only}", lambda: document.SaveAs2(docx, DOCX))
        document.Close(0)


def probe_relative_names(word, fixtures):
    """Ouvre puis enregistre sous un nom relatif, présent dans « Documents » comme dans le dossier du programme."""
    documents, current = Path(word.Options.DefaultFilePath(0)), fixtures / "programme"
    folders = {"Documents": documents, "dossier du programme": current}
    windows_documents = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_PERSONAL, None, 0))
    report("« Documents » de Word : celui de Windows", lambda: documents == windows_documents)
    # Tiré au hasard, pour ne rien écraser dans « Documents ».
    name = f"comutator-{secrets.token_hex(8)}"
    relative_names = {
        "nom": name,
        "sous-dossier\\nom": f"{name}\\{name}",
        ".\\sous-dossier\\nom": f".\\{name}\\{name}",
    }

    def opened_from(file):
        document = open_template(word, file)
        path = document.FullName
        document.Close(0)
        return [label for label, folder in folders.items() if os.path.samefile(path, folder / file)]

    def written_in(method, file, file_format):
        document = word.Documents.Add()
        getattr(document, method)(file, file_format)
        document.Close(0)
        return [label for label, folder in folders.items() if (folder / file).exists()]

    try:
        for folder in folders.values():
            (folder / name).mkdir(parents=True)
            for file in (folder / f"{name}.docx", folder / name / f"{name}.docx"):
                shutil.copyfile(fixtures / "template-limites.docx", file)
        os.chdir(current)
        for case, relative in relative_names.items():
            report(f"Open, « {case}.docx » : dossier", lambda: opened_from(f"{relative}.docx"))
            for method, suffix, file_format in (
                ("SaveAs2", "docx", DOCX),
                ("SaveAs2", "pdf", PDF),
                ("ExportAsFixedFormat", "pdf", PDF),
            ):
                file = f"{relative}-{method}.{suffix}"
                report(f"{method}, « {case}.{suffix} » : dossier", lambda: written_in(method, file, file_format))
    finally:
        os.chdir(fixtures)
        for folder in folders.values():
            shutil.rmtree(folder / name, ignore_errors=True)
            for file in folder.glob(f"{name}*.*"):
                file.unlink()


def probe_double_errors(word, fixtures):
    """Fait deux erreurs dans la même demande."""
    document = open_template(word, fixtures / "template-limites.docx")
    absent = str(fixtures / "absent" / "x")
    report("SaveAs2, format inconnu et dossier absent", lambda: document.SaveAs2(absent, 9999))
    report("ExportAsFixedFormat, format inconnu et dossier absent", lambda: document.ExportAsFixedFormat(absent, 9999))
    report("valeur trop longue, repère absent", lambda: replace(document, "{{absent}}", TOO_LONG))
    report("SaveAs2, sans argument", lambda: document.SaveAs2())
    find = document.Content.Find
    document.Close(0)
    report("valeur trop longue, document fermé", lambda: execute(find, ReplaceWith=TOO_LONG))
    report("SaveAs2, format inconnu et document fermé", lambda: document.SaveAs2(absent, 9999))


def probe_find(word):
    """Relit les propriétés d'un `Find` après chaque façon de les changer."""
    document = word.Documents.Add()
    document.Content.Text = "nom nom"
    document.Content.LanguageID = ENGLISH

    def read(find):
        values = {name: getattr(find, name) for name in FIND_PROPERTIES}
        return values | {"Replacement.Text": find.Replacement.Text}

    new = read(document.Content.Find)
    report("Find neuf", lambda: new)

    def changed(find):
        """Renvoie les propriétés qui ne sont plus celles d'un `Find` neuf."""
        return {name: value for name, value in read(find).items() if value != new[name]}

    def after(action):
        find = document.Content.Find
        action(find)
        return changed(find)

    options = {"MatchCase": True, "Format": True, **OPTIONS}
    for name, value in {"Text": "nom", **options}.items():
        report(f"Find, {name} réglé à {value!r}", lambda: after(lambda find: setattr(find, name, value)))
    for name, value in {"FindText": "autre", "ReplaceWith": "Z", **options}.items():
        report(f"Find, Execute avec {name}={value!r}", lambda: after(lambda find: execute(find, **{name: value})))
    report("Find, MatchCase réglé à 1", lambda: after(lambda find: setattr(find, "MatchCase", 1)))
    report("Find, Text de 256 caractères", lambda: after(lambda find: setattr(find, "Text", TOO_LONG)))
    report("Find, Text = 12", lambda: after(lambda find: setattr(find, "Text", 12)))

    def set_replacement(find, value="Y"):
        find.Replacement.Text = value

    report("Find, Replacement.Text réglé", lambda: after(set_replacement))
    report("Find, Replacement.Text de 256 caractères", lambda: after(lambda find: set_replacement(find, TOO_LONG)))
    report("Find, Execute comme l'application cliente", lambda: after(lambda find: execute(find, FindText="absent")))

    find = document.Content.Find
    find.Text, find.MatchCase, find.Forward, find.Font.Bold = "nom", True, False, True
    set_replacement(find)
    report("Find, avant ClearFormatting", lambda: changed(find))
    find.ClearFormatting()
    report("Find, après Find.ClearFormatting", lambda: changed(find))
    find.Replacement.ClearFormatting()
    report("Find, après Replacement.ClearFormatting", lambda: changed(find))

    area = document.Content
    find = area.Find
    find.Text, find.Replacement.Text = "nom", "Y"
    report("Replacement lu deux fois", lambda: find.Replacement.Text)
    report("Range.Find lu deux fois", lambda: changed(area.Find))
    report("Document.Content lu deux fois", lambda: changed(document.Content.Find))
    document.Close(0)


def probe_wrong_calls(word, fixtures):
    """Appelle Word de travers, au besoin par le numéro d'un membre, car pywin32 ne permet pas toutes ces fautes."""
    document = open_template(word, fixtures / "template-limites.docx")
    find = document.Content.Find
    by_number, application = find._oleobj_, word._oleobj_
    report("numéro d'un membre inconnu", lambda: application.GetIDsOfNames(0, "Inexistant"))
    report("numéro d'un argument inconnu", lambda: by_number.GetIDsOfNames(0, "Execute", "Inexistant"))
    report("nom en minuscules", lambda: application.GetIDsOfNames(0, "displayalerts"))
    report("numéro inconnu", lambda: application.Invoke(99999, 0, pythoncom.DISPATCH_PROPERTYGET, True))
    report("méthode lue comme une propriété", lambda: by_number.Invoke(31, 0, pythoncom.DISPATCH_PROPERTYGET, True))
    report("propriété appelée comme une méthode", lambda: application.Invoke(23, 0, pythoncom.DISPATCH_METHOD, True))
    report("un argument de trop", lambda: by_number.Invoke(31, 0, pythoncom.DISPATCH_METHOD, True, 1))
    report("propriété en lecture seule", lambda: application.Invoke(6, 0, pythoncom.DISPATCH_PROPERTYPUT, False, 1))
    report("argument impossible à convertir", lambda: execute(find, MatchCase="abc"))

    def set_and_read(target, name, value):
        setattr(target, name, value)
        return getattr(target, name)

    for target, name, values in (
        (find, "MatchCase", ("abc",)),
        (word, "Visible", (True, -1, "abc", False)),
        (word, "DisplayAlerts", (True, -1, -2, 5, "abc", 0)),
    ):
        for value in values:
            report(f"{name} = {value!r}, puis relu", lambda: set_and_read(target, name, value))
    document.Close(0)


def open_and_list_calls(word, fixtures):
    """Remplit un document, et renvoie avec lui les appels que l'application cliente peut faire sur ses objets."""
    documents = word.Documents
    document = open_template(word, fixtures / "template-limites.docx")
    area = document.Content
    find = area.Find
    replacement = find.Replacement
    template, path = str(fixtures / "template.docx"), str(fixtures / "trop-tard")
    replace(document, "{{nom}}", "Dupont")
    # pywin32 demande à Word le numéro d'un membre lors de son premier emploi. Une fois Word quitté, c'est trop tard.
    for thing, names in (
        (document, ("Content", "SaveAs2", "ExportAsFixedFormat", "Close")),
        (find, ("Text", "MatchCase", "ClearFormatting", "Execute")),
        (replacement, ("Text", "ClearFormatting")),
    ):
        for name in names:
            getattr(thing, name)
    return document, {
        "Application.Documents": lambda: bool(word.Documents),
        "Application.Visible": lambda: word.Visible,
        "Application.Visible = False": lambda: setattr(word, "Visible", False),
        "Documents.Open": lambda: open_template(word, template).Close(0),
        "Documents.Open, Documents gardé": lambda: documents.Open(template, False, True).Close(0),
        "Document.Content": lambda: bool(document.Content),
        "Document.SaveAs2": lambda: document.SaveAs2(path, DOCX),
        "Document.ExportAsFixedFormat": lambda: document.ExportAsFixedFormat(path, PDF),
        "Document.Close": lambda: document.Close(0),
        "Range.Find": lambda: bool(area.Find),
        "Find.Text": lambda: find.Text,
        "Find.Text = 'x'": lambda: setattr(find, "Text", "x"),
        "Find.MatchCase = True": lambda: setattr(find, "MatchCase", True),
        "Find.ClearFormatting": lambda: find.ClearFormatting(),
        "Find.Replacement": lambda: bool(find.Replacement),
        "Find.Execute": lambda: execute(find, Replace=REPLACE_ALL),
        "Find.Wrap, jamais lu jusque-là": lambda: find.Wrap,
        "Replacement.Text": lambda: replacement.Text,
        "Replacement.Text = 'x'": lambda: setattr(replacement, "Text", "x"),
        "Replacement.ClearFormatting": lambda: replacement.ClearFormatting(),
        "Application.Quit": lambda: word.Quit(0),
    }


def probe_late_calls(word, fixtures):
    """Emploie des objets dont le document est fermé, puis dont Word est quitté."""

    def report_calls(moment, calls):
        for name, call in calls.items():
            report(f"{moment}, {name}", call)

    document, calls = open_and_list_calls(word, fixtures)
    document.Close(0)
    del calls["Application.Quit"]
    report_calls("après Close", calls)
    _, calls = open_and_list_calls(word, fixtures)
    report("Quit(0) avec un document modifié", lambda: word.Quit(0))
    report_calls("aussitôt après Quit", calls)
    time.sleep(5)
    report_calls("5 s après Quit", calls)


def probe_closing(fixtures, titles):
    """Ferme ou quitte sans dire s'il faut enregistrer."""
    path = fixtures / "a-fermer.docx"
    template = (fixtures / "template-limites.docx").read_bytes()
    for method in ("Close", "Quit"):
        for read_only, modified in ((True, False), (True, True), (False, False), (False, True)):
            path.write_bytes(template)
            word = start_word()
            document = word.Documents.Open(str(path), False, read_only)
            if modified:
                replace(document, "{{nom}}", "Dupont")
            titles.clear()
            case = f"{method}(), ReadOnly={read_only}, modifié={modified}"
            report(case, {"Close": document.Close, "Quit": word.Quit}[method])
            # Le temps que Word ouvre sa fenêtre, ou qu'il finisse.
            time.sleep(5)
            report(
                f"{case} : fenêtres ouvertes, fichier intact, nombre de Word",
                lambda: [titles, path.read_bytes() == template, count_words()],
            )
            quit_word(word)
            while count_words():
                time.sleep(0.5)


def main(fixtures):
    fixtures = Path(fixtures).resolve()
    titles = []
    threading.Thread(target=cancel_windows, args=(titles,), daemon=True).start()
    probe_instances(fixtures)
    word = start_word()
    try:
        probe_opening(word, fixtures)
        probe_open_files(word, fixtures)
        probe_relative_names(word, fixtures)
        probe_double_errors(word, fixtures)
        probe_find(word)
        probe_wrong_calls(word, fixtures)
        probe_late_calls(word, fixtures)
    finally:
        quit_word(word)
    while count_words():
        time.sleep(0.5)
    probe_closing(fixtures, titles)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(*sys.argv[1:])
