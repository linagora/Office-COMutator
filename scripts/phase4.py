"""Phase 4 : dans la VM Windows, l'application cliente travaille dix fois, puis à côté d'autres, puis malgré des pannes.

Usage : python phase4.py DOSSIER onlyoffice|euro-office|word SÉRIES
Avec un moteur, inscrit l'adaptateur COM comme phase3.py, une seule fois pour tous les essais, puis retire tout et
fait lire par Word les documents des séries. Avec « word », pilote Word plusieurs fois de suite : ses durées servent à
comparer. Écrit chaque essai dans un dossier de DOSSIER, qui porte son nom. Se lance avec scripts/phase4.sh : sur le
Mac, qualify.py mesure le service après chaque essai, l'arrête quand l'un d'eux le demande, puis le rétablit. Voir
docs/windows-setup.md.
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
from installed_adapter import (  # noqa: E402
    CLIENT,
    PATIENTS,
    ROOT,
    TEMPLATE,
    check_adapters_stopped,
    refuse_if_named_word,
    wait_until,
)


def main(output, program, count):
    # Word fait les séries, ou lit celles d'un moteur.
    refuse_if_named_word()
    series = [f"serie-{number}" for number in range(1, count + 1)]
    if program == "word":
        prepare, trials = word, dict.fromkeys(series, produce_with_word)
    else:
        prepare, trials = com_adapter, dict.fromkeys(series, produce)
        trials |= {
            "ensemble": produce_together,
            "une-tuee": functools.partial(produce_together, killed=KILLED),
            "relance": produce_after_a_kill,
            "fautes": replay_errors,
            # En dernier : il remplace le service, dont la mémoire est relevée après chaque essai.
            "arret": produce_after_an_outage,
        }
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
            ask_mac("MESURER", output / name / "mesures.json")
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
    arguments = output / "appels-com.jsonl", CLIENT, template, patients, folder / "documents"
    return run_and_keep_documents(folder, output, ROOT / "tests" / "trace_com.py", *arguments)


def replay_errors(folder, output, trial="fautes"):
    """Rejoue avec l'adaptateur COM des erreurs relevées avec Word, et renvoie leur durée."""
    script = ROOT / "tests" / "replay_errors.py"
    return run_and_keep_documents(folder, output, script, trial, folder, output / "reponses.jsonl")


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
    with contextlib.ExitStack() as stack:

        def start(patients):
            places = folder / patients.stem, output / patients.stem
            for place in places:
                place.mkdir()
            return stack.enter_context(ClientApplication(*places, patients, folder / f"{patients.stem}.depart"))

        # Celle qui n'a qu'un patient part la première : quand elle quitte, les autres sont au milieu d'un document.
        applications = [start(patients) for patients in (SHORT, *FOUR)]
        sixth = start(killed) if killed else None
        start_together([*applications, sixth] if sixth else applications)
        if sixth:
            kill_at_work(sixth)
            if all(application.has_finished() for application in applications):
                sys.exit("Les autres applications clientes avaient déjà fini quand la sixième a été tuée.")
        wait_without_word(lambda: all(application.has_finished() for application in applications))
        seconds = time.monotonic() - started
    check_adapters_stopped()
    for application in applications:
        application.check()
    return seconds


def start_together(applications):
    """Fait commencer ces applications clientes à la suite, une fois que chacune a son objet `Application`.

    Ces objets sont créés l'un après l'autre : sans cela, les premières auraient fini quand les dernières commencent.
    """

    def all_ready():
        return len(list(applications[0].signal.parent.glob("*.pret"))) == len(applications)

    # Une application qui a échoué ne fait pas attendre les autres.
    wait_without_word(lambda: all_ready() or any(application.has_finished() for application in applications))
    for application in applications:
        application.signal.touch()
        # Au même pas, elles fermeraient leurs documents ensemble : aucune ne quitterait à côté d'un document ouvert.
        time.sleep(0.2)


def produce_after_a_kill(folder, output):
    """Tue l'application cliente en plein travail, la relance aussitôt, et renvoie la durée de la seconde."""
    with ClientApplication(folder, output) as application:
        kill_at_work(application)
        # Sans attendre que son adaptateur COM s'arrête.
        seconds = produce(folder, output)
    check_adapters_stopped()
    return seconds


def produce_after_an_outage(folder, output):
    """Perd le service en plein travail. Une fois qu'il est revenu, lance une nouvelle application cliente."""
    try:
        seconds = replay_errors(folder, output, "arret")
    finally:
        # Même après un échec : la mesure qui suit a besoin du service.
        ask_mac("RETABLIR", output / "retabli")
    return seconds + produce(folder, output)


def kill_at_work(application):
    """Tue une application cliente dès son premier PDF enregistré."""
    wait_without_word(lambda: any(application.documents.glob("*.pdf")) or application.has_finished())
    if application.has_finished():
        sys.exit("L'application cliente à tuer avait déjà fini.")
    application.kill()


def ask_mac(order, answer):
    """Demande au Mac de mesurer ou de rétablir le service, puis attend sa réponse, un fichier du dossier de l'essai."""
    print(order, answer.parent.name, flush=True)
    # Sur un Mac très chargé, Docker met parfois plus de deux minutes à répondre.
    if not wait_until(answer.exists, 300):
        sys.exit("Le Mac ne répond plus.")


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(Path(sys.argv[1]), sys.argv[2], int(sys.argv[3]))
