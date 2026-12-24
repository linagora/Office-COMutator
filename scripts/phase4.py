"""Phase 4 : lance l'application cliente plusieurs fois de suite, puis plusieurs à la fois, dans la VM Windows.

Usage : python phase4.py DOSSIER onlyoffice|euro-office|word SÉRIES
Avec un moteur, inscrit l'adaptateur COM comme phase3.py, une seule fois pour tous les essais, puis retire tout et
fait lire par Word les documents des séries. Avec « word », pilote Word plusieurs fois de suite : ses durées servent à
comparer. Écrit chaque essai dans son dossier : DOSSIER/serie-N, DOSSIER/ensemble et DOSSIER/une-tuee. Se lance avec
scripts/phase4.sh : sur le Mac, qualify.py mesure le service après chaque essai. Voir docs/windows-setup.md.
"""

import contextlib
import functools
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from phase1 import TIMEOUT_SECONDS, WORD_SERIES, run, wait_for_word_to_exit, word_is_running
from phase3 import ClientApplication, com_adapter, produce, wait_without_word

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tests"))
from check_documents import FOUR, KILLED, SHORT  # noqa: E402
from installed_adapter import PATIENTS, ROOT, TEMPLATE, stop_adapters, wait_until  # noqa: E402


def main(output, program, count):
    series = [f"serie-{number}" for number in range(1, count + 1)]
    if program == "word":
        prepare, trials = word, dict.fromkeys(series, produce_with_word)
    else:
        prepare, trials = com_adapter, dict.fromkeys(series, produce)
        trials |= {"ensemble": produce_together, "une-tuee": functools.partial(produce_together, killed=KILLED)}
    failed = False
    with prepare(output) as folder:
        for name, trial in trials.items():
            (folder / name).mkdir()
            (output / name).mkdir()
            try:
                seconds = trial(folder / name, output / name)
                print(f"{name} : {seconds:.1f} s", flush=True)
            except (SystemExit, OSError, subprocess.SubprocessError) as failure:
                # Les essais suivants ont lieu quand même : le taux de réussite se compte sur tous.
                failed = True
                print(f"{name} : {failure}", file=sys.stderr, flush=True)
            # Resté ouvert, il arrête tout : l'application cliente suivante s'y rattacherait.
            wait_for_word_to_exit()
            ask_for_measures(output / name)
    if program != "word":
        # L'adaptateur COM est retiré : c'est bien Word qui lit. Sur un Mac très chargé, il met une minute par document.
        read_with_word = ROOT / "tests" / "read_with_word.py"
        run("lecture par Word", read_with_word, output, WORD_SERIES, timeout=2 * TIMEOUT_SECONDS)
    if failed:
        sys.exit(1)


@contextlib.contextmanager
def word(output):
    """Vérifie que Word n'est pas ouvert, et donne un dossier temporaire."""
    if word_is_running():
        sys.exit("Fermer Word avant de lancer ce script.")
    with tempfile.TemporaryDirectory() as name:
        yield Path(name)


def produce_with_word(folder, output):
    """Fait la même chose que `produce`, avec Word et l'application cliente d'origine."""
    template, patients = shutil.copy(TEMPLATE, folder), shutil.copy(PATIENTS, folder)
    trace, client = ROOT / "tests" / "trace_com.py", ROOT / "client" / "generate.py"
    arguments = output / "appels-com.jsonl", client, template, patients, folder / "documents"
    return run_and_keep_documents(folder, output, trace, *arguments)


def run_and_keep_documents(folder, output, *command):
    """Exécute un script Python et renvoie sa durée. Garde ce qu'il a mis dans documents/, même après un échec."""
    started = time.monotonic()
    try:
        command = [sys.executable, "-B", "-X", "utf8", *command]
        subprocess.run(command, check=True, timeout=TIMEOUT_SECONDS)
        return time.monotonic() - started
    finally:
        if (documents := folder / "documents").exists():
            shutil.copytree(documents, output, dirs_exist_ok=True)


def produce_together(folder, output, killed=None):
    """Lance cinq applications clientes à la fois, chacune avec ses patients, et renvoie leur durée.

    `killed` donne les patients d'une sixième, qui est tuée en plein travail.
    """
    started = time.monotonic()
    signal = folder / "depart"
    with contextlib.ExitStack() as stack:

        def start(patients):
            places = folder / patients.stem, output / patients.stem
            for place in places:
                place.mkdir()
            return stack.enter_context(ClientApplication(*places, patients, signal))

        applications = [start(patients) for patients in (*FOUR, SHORT)]
        sixth = start(killed) if killed else None
        start_together(signal, [*applications, sixth] if sixth else applications)
        if sixth:
            kill_at_work(sixth)
            if all(application.has_finished() for application in applications):
                sys.exit("Les autres applications clientes avaient déjà fini quand la sixième a été tuée.")
        wait_without_word(lambda: all(application.has_finished() for application in applications))
        seconds = time.monotonic() - started
    if not stop_adapters():
        sys.exit("Un adaptateur COM reste ouvert alors que toutes les applications clientes sont arrêtées.")
    for application in applications:
        application.check()
    return seconds


def start_together(signal, applications):
    """Fait commencer ces applications clientes ensemble, une fois que chacune a son objet `Application`.

    Ces objets sont créés l'un après l'autre : sans cela, les premières auraient fini quand les dernières commencent.
    """

    def all_ready():
        return len(list(signal.parent.glob("*.pret"))) == len(applications)

    # Une application qui a échoué ne fait pas attendre les autres.
    wait_without_word(lambda: all_ready() or any(application.has_finished() for application in applications))
    signal.touch()


def kill_at_work(application):
    """Tue une application cliente dès son premier PDF enregistré."""
    wait_without_word(lambda: any(application.documents.glob("*.pdf")) or application.has_finished())
    if application.has_finished():
        sys.exit("L'application cliente à tuer avait déjà fini.")
    application.kill()


def ask_for_measures(output):
    """Demande au Mac de relever la mémoire du service et sa propre charge, puis attend que ce soit fait."""
    print("MESURER", output.name, flush=True)
    # Sur un Mac très chargé, Docker met parfois plus de deux minutes à répondre.
    if not wait_until((output / "mesures.json").exists, 300):
        sys.exit("Le Mac ne répond plus.")


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(Path(sys.argv[1]), sys.argv[2], int(sys.argv[3]))
