"""Phase 3 : produit des documents avec l'adaptateur COM au lieu de Word, dans la VM Windows.

Usage : python phase3.py DOSSIER
Inscrit l'adaptateur COM pour le compte courant, lance l'application cliente de la phase 1, changée d'une ligne, puis
retire tout. Lit les réglages dans DOSSIER/adapter.env. Écrit dans DOSSIER les documents, les appels COM de
l'application cliente et le journal de l'adaptateur COM. Voir docs/windows-setup.md.
"""

import contextlib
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
    prepare_client_application,
    read_registry,
    refuse_if_installed,
    registered_keys,
    stop_adapters,
    word_calls,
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
    calls, documents = output / "appels-com.jsonl", folder / "documents"
    # Comme à la phase 1, elle ne lit et n'écrit que sur le disque de la VM.
    template, patients = shutil.copy(TEMPLATE, folder), shutil.copy(PATIENTS, folder)
    command = prepare_client_application(folder, calls, documents, template, patients)
    started = time.monotonic()
    try:
        run_without_word(command)
        seconds = time.monotonic() - started
    finally:
        # Même après un échec : l'application cliente a pu en enregistrer plusieurs avant.
        if documents.exists():
            shutil.copytree(documents, output, dirs_exist_ok=True)
    if calls.read_text(encoding="utf-8") != word_calls():
        sys.exit("L'application cliente n'a pas fait les mêmes appels qu'avec Word.")
    return seconds


def run_without_word(command):
    """Lance l'application cliente et attend qu'elle réussisse. Word ne doit pas démarrer."""
    started = time.monotonic()
    with subprocess.Popen(command) as program:
        while program.poll() is None:
            # Lister les processus sans arrêt ralentirait l'essai.
            with contextlib.suppress(subprocess.TimeoutExpired):
                program.wait(0.5)
            if word_is_running():
                program.kill()
                sys.exit("Word a démarré pendant l'essai.")
            if time.monotonic() - started > TIMEOUT_SECONDS:
                program.kill()
                sys.exit(f"L'application cliente n'a pas fini en {TIMEOUT_SECONDS} s.")
    if program.returncode:
        sys.exit("L'application cliente a échoué.")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(Path(sys.argv[1]))
