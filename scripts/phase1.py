"""Phase 1 : produit la référence avec Microsoft Word, dans la VM Windows.

Usage : python phase1.py
Écrit dans artifacts/reference/ trois séries de documents, le journal des appels COM de
l'application cliente, les comportements de Word, la vie de ses objets et ses réponses aux questions
posées aussi à l'adaptateur COM. Voir docs/windows-setup.md.
"""

import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
REFERENCE = REPO / "artifacts" / "reference"
# La série à laquelle se comparent les documents d'un moteur.
WORD_SERIES = REFERENCE / "serie-1"
# Les questions à Word ont pris plus de dix minutes sur un Mac très chargé.
TIMEOUT_SECONDS = 1800


def word_is_running():
    command = ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE"]
    return b"WINWORD.EXE" in subprocess.run(command, capture_output=True, check=True).stdout


def wait_for_word_to_exit():
    deadline = time.monotonic() + 30
    while word_is_running():
        if time.monotonic() > deadline:
            sys.exit("Word tourne encore après 30 s.")
        time.sleep(0.5)


def run(name, *command, stdout=None, timeout=TIMEOUT_SECONDS):
    started = time.monotonic()
    subprocess.run([sys.executable, "-B", *map(str, command)], check=True, timeout=timeout, stdout=stdout)
    print(f"{name} : {time.monotonic() - started:.1f} s", flush=True)
    wait_for_word_to_exit()


def main():
    # Importé ici : qualify.py lit aussi ce fichier, sur le Mac, où le registre de Windows n'existe pas.
    sys.path.insert(0, str(REPO / "tests"))
    from installed_adapter import refuse_if_named_word

    refuse_if_named_word()
    # Le client s'attacherait à une instance déjà ouverte, puis la fermerait.
    if word_is_running():
        sys.exit("Fermer Word avant de lancer ce script.")

    with tempfile.TemporaryDirectory() as folder:
        fixtures, output = Path(folder, "fixtures"), Path(folder, "reference")
        shutil.copytree(REPO / "fixtures", fixtures)
        output.mkdir()
        client = [REPO / "client" / "generate.py", fixtures / "template.docx", fixtures / "patients.csv"]
        run("première série", *client, output / "serie-1")
        run("seconde série", *client, output / "serie-2")
        run(
            "journal COM",
            REPO / "tests" / "trace_com.py",
            output / "appels-com.jsonl",
            *client,
            output / "serie-tracee",
        )
        with open(output / "comportements.jsonl", "wb") as file:
            run("comportements", "-X", "utf8", REPO / "tests" / "probe_word.py", fixtures, output, stdout=file)
        with open(output / "objets.jsonl", "wb") as file:
            run("objets", "-X", "utf8", REPO / "tests" / "probe_objects.py", fixtures, stdout=file)
        for name, script, file_name in (
            ("réponses", "word_answers.py", "reponses.jsonl"),
            ("réponses aux autres applications", "application_answers.py", "reponses-applications.jsonl"),
        ):
            with open(output / file_name, "wb") as file:
                run(name, "-X", "utf8", REPO / "tests" / script, "Word.Application", fixtures, stdout=file)
        shutil.rmtree(REFERENCE, ignore_errors=True)
        shutil.copytree(output, REFERENCE)


if __name__ == "__main__":
    main()
