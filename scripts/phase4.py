"""Phase 4 : lance plusieurs fois de suite l'application cliente, dans la VM Windows.

Usage : python phase4.py DOSSIER onlyoffice|euro-office|word SÉRIES
Avec un moteur, inscrit l'adaptateur COM comme phase3.py, une seule fois pour toutes les séries, puis retire tout et
fait lire les documents par Word. Avec « word », pilote Word, dont les durées servent à comparer. Écrit chaque série
dans DOSSIER/serie-N. Se lance avec scripts/phase4.sh : sur le Mac, qualify.py mesure le service après chaque série.
Voir docs/windows-setup.md.
"""

import contextlib
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from phase1 import TIMEOUT_SECONDS, WORD_SERIES, run, wait_for_word_to_exit, word_is_running
from phase3 import com_adapter, produce

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tests"))
from installed_adapter import PATIENTS, ROOT, TEMPLATE, wait_until  # noqa: E402


def main(output, program, count):
    prepare, run_client = (word, produce_with_word) if program == "word" else (com_adapter, produce)
    failed = False
    with prepare(output) as folder:
        for number in range(1, count + 1):
            name = f"serie-{number}"
            (folder / name).mkdir()
            (output / name).mkdir()
            try:
                seconds = run_client(folder / name, output / name)
                print(f"{name} : {seconds:.1f} s", flush=True)
            except (SystemExit, OSError, subprocess.SubprocessError) as failure:
                # Les séries suivantes ont lieu quand même : le taux de réussite se compte sur toutes.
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
    documents = folder / "documents"
    template, patients = shutil.copy(TEMPLATE, folder), shutil.copy(PATIENTS, folder)
    trace, client = ROOT / "tests" / "trace_com.py", ROOT / "client" / "generate.py"
    command = [sys.executable, "-B", "-X", "utf8", trace, output / "appels-com.jsonl"]
    started = time.monotonic()
    try:
        subprocess.run([*command, client, template, patients, documents], check=True, timeout=TIMEOUT_SECONDS)
        return time.monotonic() - started
    finally:
        if documents.exists():
            shutil.copytree(documents, output, dirs_exist_ok=True)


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
