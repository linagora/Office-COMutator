"""Phase 3 : produit des documents avec l'adaptateur COM au lieu de Word, dans la VM Windows.

Usage : python phase3.py DOSSIER
Inscrit l'adaptateur COM pour le compte courant, lance l'application cliente de la phase 1, changée d'une ligne, puis
retire tout. Lit les réglages dans DOSSIER/adapter.env. Écrit dans DOSSIER les documents, les appels COM de
l'application cliente et le journal de l'adaptateur COM. Voir docs/windows-setup.md.
"""

import contextlib
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from phase1 import TIMEOUT_SECONDS, word_is_running

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tests"))
from installed_adapter import (  # noqa: E402
    COMPILED_ADAPTER,
    JOURNAL,
    PATIENTS,
    SETTINGS,
    TEMPLATE,
    read_registry,
    refuse_if_installed,
    registered_keys,
    stop_adapters,
    traced_command,
    wait_until,
    word_calls,
    write_changed_client,
)


def main(output):
    with com_adapter(output) as folder:
        print(f"documents produits en {produce(folder, output):.1f} s", flush=True)


@contextlib.contextmanager
def com_adapter(output):
    """Inscrit l'adaptateur COM le temps d'un essai, donne un dossier temporaire, puis retire tout."""
    refuse_if_installed()
    if word_is_running():
        sys.exit("Fermer Word avant de lancer ce script.")
    before = read_registry()
    with tempfile.TemporaryDirectory() as name:
        folder = Path(name)
        # Sur le disque de la VM : Windows se méfie d'un programme lancé depuis un dossier partagé.
        adapter = shutil.copytree(COMPILED_ADAPTER, folder / "com-adapter")
        try:
            install(adapter, output)
            yield folder
        finally:
            problems = remove(adapter, output)
            # Affichés ici : après un échec de l'essai, la suite n'est pas exécutée.
            for problem in problems:
                print(problem, file=sys.stderr)
    if problems:
        sys.exit(1)
    after = read_registry()
    if others := sorted(key for key in before.keys() | after.keys() if before.get(key) != after.get(key)):
        print("autres clés de registre changées pendant l'essai :", *others, sep="\n  ")


def install(adapter, output):
    """Inscrit l'adaptateur COM avec les réglages de l'essai."""
    shutil.copy(output / SETTINGS.name, SETTINGS)
    # Relevé juste avant et juste après chaque commande : Windows change parfois d'autres clés de lui-même.
    # Il crée aussi la clé CLSID, si ce compte n'en avait pas encore.
    expected = {r"Software\Classes\CLSID": []} | read_registry() | registered_keys(adapter)
    subprocess.run([adapter / "register.cmd"], stdout=subprocess.DEVNULL, check=True)
    if read_registry() != expected:
        sys.exit("L'inscription n'a pas ajouté exactement les clés attendues.")


def remove(adapter, output):
    """Retire tout. Renvoie ce qui ne s'est pas passé comme prévu."""
    problems, keys = [], registered_keys(adapter)
    expected = {key: values for key, values in read_registry().items() if key not in keys}
    subprocess.run([adapter / "unregister.cmd"], stdout=subprocess.DEVNULL)
    if read_registry() != expected:
        problems.append("Le retrait n'a pas supprimé exactement les clés attendues.")
    if not stop_adapters():
        problems.append("L'adaptateur COM ne s'est pas arrêté de lui-même.")
    SETTINGS.unlink(missing_ok=True)
    if JOURNAL.exists():
        shutil.move(JOURNAL, output)
    return problems


def produce(folder, output):
    """Lance l'application cliente, garde ses documents et renvoie sa durée.

    Ses appels doivent être ceux que Word a reçus.
    """
    started = time.monotonic()
    with ClientApplication(folder, output) as application:
        wait_without_word(application.has_finished)
        seconds = time.monotonic() - started
    application.check()
    if application.calls.read_text(encoding="utf-8") != word_calls():
        sys.exit("L'application cliente n'a pas fait les mêmes appels qu'avec Word.")
    return seconds


class ClientApplication:
    """L'application cliente, changée d'une ligne, au travail dans un dossier de la VM.

    Avec `signal`, elle attend que ce fichier existe pour commencer, une fois son objet `Application` obtenu.
    """

    def __init__(self, folder, output, patients=PATIENTS, signal=None):
        self.output, self.calls, self.documents = output, output / "appels-com.jsonl", folder / "documents"
        self.signal = signal
        # Comme à la phase 1, elle ne lit et n'écrit que sur le disque de la VM.
        template, patients = shutil.copy(TEMPLATE, folder), shutil.copy(patients, folder)
        client = write_changed_client(folder)
        command = traced_command(client, self.calls, self.documents, template, patients)
        self.program = subprocess.Popen(command, env=os.environ | ({"START_SIGNAL": str(signal)} if signal else {}))

    def __enter__(self):
        return self

    def __exit__(self, *_):
        """L'arrête si elle travaille encore, et garde ses documents, même après un échec."""
        self.kill()
        if self.documents.exists():
            # L'adaptateur COM d'une application tuée écrit peut-être encore un fichier, sous un nom provisoire.
            shutil.copytree(self.documents, self.output, dirs_exist_ok=True, ignore=shutil.ignore_patterns("~*.tmp"))

    def has_finished(self):
        return self.program.poll() is not None

    def kill(self):
        if not self.has_finished():
            # Le `python.exe` d'un environnement virtuel ne fait qu'en lancer un autre : /t arrête les deux.
            subprocess.run(["taskkill", "/f", "/t", "/pid", str(self.program.pid)], capture_output=True)
            self.program.wait(30)

    def check(self):
        if self.program.returncode:
            sys.exit("L'application cliente a échoué.")


def wait_without_word(condition):
    """Attend que le travail des applications clientes remplisse une condition. Word ne doit pas démarrer."""
    deadline, done = time.monotonic() + TIMEOUT_SECONDS, False
    while not done:
        # Lister les processus sans arrêt ralentirait l'essai.
        done = wait_until(condition, 0.5)
        if word_is_running():
            sys.exit("Word a démarré pendant l'essai.")
        if not done and time.monotonic() > deadline:
            sys.exit(f"Le travail n'a pas fini en {TIMEOUT_SECONDS} s.")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(Path(sys.argv[1]))
