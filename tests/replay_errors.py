"""Rejoue des erreurs avec l'adaptateur COM devant un vrai moteur, dans la VM Windows.

Usage : python tests/replay_errors.py fautes|arret DOSSIER RÉPONSES.jsonl
« fautes » fait les mêmes fautes que word_answers.py avec Word, et enregistre malgré elles les documents des patients
dans DOSSIER/documents. « arret » enregistre sans relâche jusqu'à perdre le service, puis demande un nouvel objet
`Application`. Note les réponses reçues, que compare_errors.py compare à celles de Word. Se lance avec
scripts/phase4.py.
"""

import csv
import json
import shutil
import sys
import time
from pathlib import Path

import win32com.client
from compare_errors import NO_SERVICE, NOT_FOUND
from docx_package import package_problems
from installed_adapter import PATIENTS, PROG_ID, TEMPLATE, check_adapters_stopped
from probe_word import DOCX, PDF, execute, replace
from word_answers import Program, answer_to, locked

LOCKED_CONTENT = b"Un autre programme tient ce fichier."


def main(trial, folder, answers):
    replay = {"fautes": make_mistakes, "arret": lose_the_service}[trial]
    template, program = Path(shutil.copy(TEMPLATE, folder)), Program(PROG_ID)
    with open(answers, "w", encoding="utf-8", newline="\n") as file:

        def note(question, answer):
            print(json.dumps({"case": question, **answer}, ensure_ascii=False), file=file, flush=True)

        try:
            replay(program, template, note)
        finally:
            program.quit()


def timed(call):
    """Fait un appel, et donne sa réponse avec sa durée."""
    started = time.monotonic()
    return answer_to(call) | {"seconds": round(time.monotonic() - started, 2)}


def make_mistakes(program, template, note):
    """Demande un modèle absent. Puis, pour chaque document, cherche un texte absent et vise un fichier verrouillé."""
    with open(PATIENTS, encoding="utf-8", newline="") as file:
        rows = list(csv.DictReader(file))
    absent = str(template.with_suffix(""))
    note("Open, nom sans extension", timed(lambda: bool(program.open(absent, False, True))))
    # Le même nom qu'avec Word, même pour un PDF.
    busy = template.parent / "verrou" / "verrouillé.docx"
    busy.parent.mkdir()
    busy.write_bytes(LOCKED_CONTENT)
    for pdf_method in ("SaveAs2", "ExportAsFixedFormat"):
        documents = template.parent / "documents" / pdf_method
        documents.mkdir(parents=True)
        for row in rows:
            document = program.open(str(template), False, True)
            note(NOT_FOUND, timed(lambda: execute(document.Content.Find, FindText="abc")))
            for field, value in row.items():
                replace(document, "{{%s}}" % field, value)
            for method, file_format, suffix in (("SaveAs2", DOCX, ".docx"), (pdf_method, PDF, ".pdf")):
                save = getattr(document, method)
                with locked(busy):
                    answer = timed(lambda: save(str(busy), file_format))
                note(f"{method}, format {file_format}, nom d'un fichier verrouillé", answer)
                save(str(documents / f"{row['nom']}_{row['prenom']}{suffix}"), file_format)
            document.Close(0)
    if {path.name: path.read_bytes() for path in busy.parent.iterdir()} != {busy.name: LOCKED_CONTENT}:
        sys.exit("Un enregistrement refusé a changé le fichier verrouillé, ou en a laissé un autre à côté.")


def lose_the_service(program, template, note):
    """Enregistre sous un nom après l'autre jusqu'à perdre le service, puis demande un nouvel objet `Application`."""
    document, saved = program.open(str(template), False, True), []
    folder, deadline = template.parent / "enregistrements", time.monotonic() + 300
    folder.mkdir()
    while True:
        file = folder / f"{len(saved)}.docx"
        answer = timed(lambda: document.SaveAs2(str(file), DOCX))
        if "result" not in answer:
            break
        if not saved:
            # Le travail est en cours : qualify.py peut arrêter le service.
            print("ARRETER", flush=True)
        saved.append(file)
        if time.monotonic() > deadline:
            sys.exit("Le service répond toujours, alors qu'il devait s'arrêter.")
    note("une fois Word arrêté, Document.SaveAs2", answer)
    if set(folder.iterdir()) != set(saved) or any(any(package_problems(file)) for file in saved):
        sys.exit("L'arrêt du service a laissé un fichier de trop, ou un fichier incomplet.")
    check_adapters_stopped()
    note(NO_SERVICE, timed(lambda: bool(win32com.client.DispatchEx(PROG_ID))))
    check_adapters_stopped()


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3]))
