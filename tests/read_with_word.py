"""Fait ouvrir à Word des documents, dans la VM Windows. Écrit ce qu'il y lit (lectures.jsonl) et le PDF qu'il en tire.

Usage : python tests/read_with_word.py DOSSIER [RÉFÉRENCE]
Avec une référence, lit les DOCX des séries de DOSSIER et les siens, et écrit dans DOSSIER/word/. Sinon, lit les .doc de
DOSSIER, et écrit à côté d'eux. Se lance avec scripts/phase4.py ou scripts/replay_teamworks.py, une fois l'adaptateur
COM retiré.
"""

import json
import shutil
import sys
import tempfile
import threading
from pathlib import Path

import pythoncom
import win32com.client
from installed_adapter import refuse_if_named_word
from probe_objects import cancel_windows
from probe_word import code

WD_ALERTS_ALL = -1
WD_DO_NOT_SAVE_CHANGES = 0
WD_EXPORT_FORMAT_PDF = 17
WD_STATISTIC_PAGES = 2


def main(output, reference=None):
    if reference is None:
        return read_documents({path.name: path for path in sorted(output.glob("*.doc"))}, output)
    documents = {f"reference/{path.name}": path for path in sorted(reference.glob("*.docx"))}
    documents |= {path.relative_to(output).as_posix(): path for path in sorted(output.glob("serie-*/*.docx"))}
    return read_documents(documents, output / "word")


def read_documents(documents, output):
    """Écrit dans ce dossier ce que Word lit dans des documents, {nom: fichier}, et le PDF qu'il tire de chacun."""
    refuse_if_named_word()
    output.mkdir(exist_ok=True)
    messages = []
    threading.Thread(target=cancel_windows, args=(messages,), daemon=True).start()
    # `Dispatch` se rattacherait au Word d'un autre programme.
    word = win32com.client.DispatchEx("Word.Application")
    try:
        # Word montre alors les mêmes messages qu'à qui ouvre le document à l'écran.
        word.DisplayAlerts = WD_ALERTS_ALL
        with (
            tempfile.TemporaryDirectory() as folder,
            open(output / "lectures.jsonl", "w", encoding="utf-8", newline="\n") as readings,
        ):
            for number, (name, path) in enumerate(documents.items()):
                # Comme l'application cliente, Word ne lit et n'écrit que sur le disque de la VM.
                source = Path(folder, f"{number}{path.suffix}")
                shutil.copy(path, source)
                messages.clear()
                reading = {"document": name} | read(word, source) | {"messages": messages}
                # Écrite aussitôt : si Word se bloque plus loin, les lectures déjà faites restent.
                print(json.dumps(reading, ensure_ascii=False), file=readings, flush=True)
                if (pdf := source.with_suffix(".pdf")).exists():
                    kept = output / Path(name).with_suffix(".pdf")
                    kept.parent.mkdir(exist_ok=True)
                    shutil.copy(pdf, kept)
    finally:
        word.Quit(WD_DO_NOT_SAVE_CHANGES)


def read(word, source):
    """Donne ce que Word lit dans un document, ou son erreur, et en tire un PDF."""
    try:
        document = word.Documents.Open(str(source), False, True)  # ConfirmConversions, ReadOnly
        try:
            document.ExportAsFixedFormat(str(source.with_suffix(".pdf")), WD_EXPORT_FORMAT_PDF)
            return {
                "text": document.Content.Text,
                "pages": document.ComputeStatistics(WD_STATISTIC_PAGES),
                "tables": document.Tables.Count,
                "pictures": document.Shapes.Count + document.InlineShapes.Count,
            }
        finally:
            document.Close(WD_DO_NOT_SAVE_CHANGES)
    except pythoncom.com_error as error:
        return {"error": code((error.excepinfo or [None])[-1] or error.hresult)}


if __name__ == "__main__":
    if len(sys.argv) not in (2, 3):
        sys.exit(__doc__)
    main(*map(Path, sys.argv[1:]))
