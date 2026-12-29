"""Relève dans Word la vie de ses objets : demandes d'`Application`, façons d'ouvrir et de remplir un modèle, fichiers
déjà ouverts et noms relatifs.

Usage : python probe_objects.py DOSSIER_DES_MODELES
Écrit une ligne JSON par cas, comme probe_word.py, qu'il complète pour l'adaptateur COM.
"""

import itertools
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
import win32gui
import win32process
from check_same import content
from installed_adapter import refuse_if_named_word
from probe_word import DEFAULT_FORMAT, DOCX, FIND_CONTINUE, FIND_STOP, OMITTED, PDF, execute, replace, report
from win32com.shell import shell, shellcon
from word_layout import VALUES, describe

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
    "ConfirmConversions": (False, 0),
    "ReadOnly": (True, False, -1, 0, 1),
    "AddToRecentFiles": (True, False, -1, 0, 1),
    "PasswordDocument": ("",),
    "PasswordTemplate": ("",),
    "Revert": (True, False, 0, 1),
    "WritePasswordDocument": ("",),
    "WritePasswordTemplate": ("",),
    "Format": (0,),
    "Encoding": (0,),
    "Visible": (True, False, -1, 0, 1),
    "OpenAndRepair": (False, 0),
    "DocumentDirection": (0,),
    "NoEncodingDialog": (True, False, -1, 0, 1),
    "XMLTransform": ("",),
}


def cancel_windows(titles):
    """Annule les fenêtres que Word ouvre, et note leur titre. Sans cela, l'appel qui les ouvre ne finirait pas."""
    kinds = ("#32770", "NUIDialog", "bosa_sdm_msword")
    # Fermer la fenêtre qui montre l'avancée d'une impression annulerait celle-ci.
    progress = ("Printing", "Impression")

    def look(window, _):
        if win32gui.IsWindowVisible(window) and win32gui.GetClassName(window) in kinds:
            _, number = win32process.GetWindowThreadProcessId(window)
            process = win32api.OpenProcess(win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ, False, number)
            title = win32gui.GetWindowText(window)
            if win32process.GetModuleFileNameEx(process, 0).upper().endswith("WINWORD.EXE") and title not in progress:
                titles.append(title)
                win32gui.PostMessage(window, win32con.WM_CLOSE, 0, 0)

    while True:
        win32gui.EnumWindows(look, None)
        time.sleep(0.5)


def count_words():
    command = ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"]
    return subprocess.run(command, capture_output=True, check=True).stdout.count(b"WINWORD.EXE")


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


def probe_equivalent_values(word, fixtures):
    """Remplit un modèle avec Wrap=1 et le format par défaut, puis avec les valeurs de l'application cliente.

    Dit si Word a trouvé les mêmes textes, et donne ce qui distingue les deux documents.
    """
    limits, places = fixtures / "template-limites.docx", fixtures / "template-emplacements.docx"

    def fill(template, texts, wrap, file_format):
        path = fixtures / f"rempli-{secrets.token_hex(8)}.docx"
        document = open_template(word, template)
        found = [
            execute(document.Content.Find, FindText=text, Wrap=wrap, ReplaceWith=value)
            for text, value in zip(texts, itertools.cycle(VALUES))
        ]
        document.SaveAs2(str(path), file_format)
        document.Close(0)
        return found, content(path)

    def compare(template, texts):
        found, document = fill(template, texts, FIND_CONTINUE, DEFAULT_FORMAT)
        expected_found, expected = fill(template, texts, FIND_STOP, DOCX)
        return [found == expected_found, differences(document, expected)]

    for template, texts in ((limits, ["{{nom}}"]), (places, [f"{{{{{place}}}}}" for place in describe(places)])):
        report(f"{template.name}, Wrap=1 et FileFormat=16", lambda: compare(template, texts))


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
    edited = open_template(word, template)
    replace(edited, "{{nom}}", "Dupont")

    def open_with_revert():
        document = word.Documents.Open(str(template), False, True, *[OMITTED] * 3, True)
        return [document._oleobj_ == edited._oleobj_, word.Documents.Count, "{{nom}}" in document.Content.Text]

    report("fichier déjà ouvert, Revert=True : même document, nombre, repère revenu", open_with_revert)
    report("fichier déjà ouvert, Revert=True, puis ancien document", lambda: edited.Name)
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
    # Tirés au hasard, pour ne rien écraser dans « Documents ».
    name, number = f"comutator-{secrets.token_hex(8)}", 10**9 + secrets.randbelow(10**9)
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

    def written_as_number(method, file_format):
        document = word.Documents.Add()
        # Par son numéro, car pywin32 ferait un texte du nom.
        member = document._oleobj_.GetIDsOfNames(0, method)
        try:
            document._oleobj_.Invoke(member, 0, pythoncom.DISPATCH_METHOD, True, number, file_format)
        finally:
            document.Close(0)
        return [
            f"{label} : {file.name.replace(str(number), 'nombre')}"
            for label, folder in folders.items()
            for file in folder.glob(f"{number}*")
        ]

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
        for method, file_format in (("SaveAs2", DOCX), ("ExportAsFixedFormat", PDF)):
            report(f"{method}, nom en nombre : fichiers écrits", lambda: written_as_number(method, file_format))
    finally:
        os.chdir(fixtures)
        for folder in folders.values():
            shutil.rmtree(folder / name, ignore_errors=True)
            for file in (*folder.glob(f"{name}*.*"), *folder.glob(f"{number}*")):
                file.unlink()


def main(fixtures):
    refuse_if_named_word()
    fixtures = Path(fixtures).resolve()
    threading.Thread(target=cancel_windows, args=([],), daemon=True).start()
    probe_instances(fixtures)
    word = win32com.client.DispatchEx("Word.Application")
    try:
        word.DisplayAlerts = 0
        probe_opening(word, fixtures)
        probe_equivalent_values(word, fixtures)
        probe_open_files(word, fixtures)
        probe_relative_names(word, fixtures)
    finally:
        word.Quit(0)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(*sys.argv[1:])
