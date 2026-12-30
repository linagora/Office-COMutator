"""L'adaptateur COM installé pour le compte Windows courant, et l'application cliente qui l'emploie."""

import csv
import os
import subprocess
import sys
import time
import winreg
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE, PATIENTS = ROOT / "fixtures" / "template.docx", ROOT / "fixtures" / "patients.csv"
CLIENT = ROOT / "client" / "generate.py"
# Une autre application cliente, qui fait les appels de Teamworks.
TYPING_CLIENT = ROOT / "client" / "type_values.py"
COMPILED_ADAPTER = ROOT / "artifacts" / "com-adapter"
PROG_ID = "Comutator.Application"
CLSID = "{1762140F-8029-4FD8-AB7F-DADEFFE8C068}"
# La clé que `register-as-word.cmd` ajoute au compte.
WORD_KEY = r"Software\Classes\Word.Application"
FOLDER = Path(os.environ["LOCALAPPDATA"], "Office-COMutator")
SETTINGS = FOLDER / "adapter.env"
JOURNAL = FOLDER / "adapter.log"
PREVIOUS_JOURNAL = FOLDER / "adapter.log.1"


def read_registry(path=r"Software\Classes"):
    """Relève les clés du compte courant où COM cherche ses objets, avec leurs valeurs."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
            subkeys, values, _ = winreg.QueryInfoKey(key)
            found = {path: [winreg.EnumValue(key, i) for i in range(values)]}
            names = [winreg.EnumKey(key, i) for i in range(subkeys)]
    except OSError:
        # Un autre programme a pu supprimer cette clé entre-temps : cela ne doit pas empêcher un retrait.
        return {path: None}
    for name in names:
        # Windows y note sans cesse des dates, et COM n'y cherche rien.
        if name != "Local Settings":
            found |= read_registry(rf"{path}\{name}")
    return found


def registered_keys(folder):
    """Les clés que `register.cmd` doit ajouter quand il est dans ce dossier, avec leurs valeurs."""
    return {
        rf"Software\Classes\{PROG_ID}": [],
        rf"Software\Classes\{PROG_ID}\CLSID": [("", CLSID, winreg.REG_SZ)],
        rf"Software\Classes\CLSID\{CLSID}": [],
        rf"Software\Classes\CLSID\{CLSID}\LocalServer32": [("", f'"{folder / "PocWord.exe"}"', winreg.REG_SZ)],
    }


def refuse_if_installed():
    """Arrête le programme plutôt que d'écraser une installation existante."""
    installed = [str(file) for file in (SETTINGS, JOURNAL) if file.exists()]
    installed += [key for key in read_registry() if CLSID in key or PROG_ID in key]
    installed += [f"processus {number}" for number in running_adapters()]
    if installed:
        sys.exit(f"L'adaptateur COM est déjà installé pour ce compte. À retirer d'abord : {installed}")


def refuse_if_named_word():
    """Arrête le programme si le nom de Word donne l'adaptateur COM : il serait comparé à lui-même."""
    try:
        # Lu comme le fait COM : la clé du compte, sinon celle d'Office.
        found = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID")
    except OSError:
        return
    if found.upper() == CLSID:
        sys.exit("Sous le nom de Word, c'est l'adaptateur COM qui répond. Lancer d'abord unregister-as-word.cmd.")


def running_adapters():
    """Numéros des processus de l'adaptateur COM."""
    command = ["tasklist", "/fi", "imagename eq PocWord.exe", "/fo", "csv", "/nh"]
    # S'il n'y en a pas, Windows répond par une phrase dans sa langue, qui n'est pas en UTF-8.
    done = subprocess.run(command, capture_output=True, encoding="utf-8", errors="replace", check=True)
    return {int(row[1]) for row in csv.reader(done.stdout.splitlines()) if len(row) > 1}


def wait_until(condition, seconds=10):
    """Attend une condition, et dit si elle a été remplie à temps."""
    deadline = time.monotonic() + seconds
    while not condition() and time.monotonic() < deadline:
        time.sleep(0.05)
    return condition()


def stop_adapters(seconds=10):
    """Laisse aux adaptateurs COM le temps de s'arrêter, puis les arrête. Dit s'ils l'ont fait d'eux-mêmes."""
    stopped = wait_until(lambda: not running_adapters(), seconds)
    if not stopped:
        subprocess.run(["taskkill", "/f", "/im", "PocWord.exe"], capture_output=True)
        wait_until(lambda: not running_adapters())
    return stopped


def check_adapters_stopped():
    """Interrompt un essai si un adaptateur COM ne s'est pas arrêté de lui-même."""
    if not stop_adapters():
        sys.exit("Un adaptateur COM tourne encore, alors qu'il devait s'arrêter.")


def write_changed_client(folder):
    """Écrit dans ce dossier l'application cliente, où seul change le nom de l'objet qu'elle demande à Windows.

    Renvoie ce fichier.
    """
    original = CLIENT.read_bytes()
    changed = original.replace(b'"Word.Application"', f'"{PROG_ID}"'.encode())
    lines = zip(original.splitlines(), changed.splitlines(), strict=True)
    if sum(before != after for before, after in lines) != 1:
        sys.exit("client/generate.py doit nommer Word.Application sur une seule ligne.")
    client = folder / CLIENT.name
    client.write_bytes(changed)
    return client


def traced_command(client, calls, output, template=TEMPLATE, patients=PATIENTS):
    """La commande qui lance cette application cliente et qui note ses appels COM."""
    trace = ROOT / "tests" / "trace_com.py"
    return [sys.executable, "-B", "-X", "utf8", trace, calls, client, template, patients, output]


def word_calls():
    """Les appels que l'application cliente a faits à Word, tels que l'adaptateur COM doit les recevoir."""
    calls = (ROOT / "tests" / "word_calls.jsonl").read_text(encoding="utf-8")
    # Seul écart : Word décrit le document ouvert comme un objet COM quelconque, sans dire qu'il se pilote.
    return calls.replace('"VT_13"', '"DISPATCH"')
