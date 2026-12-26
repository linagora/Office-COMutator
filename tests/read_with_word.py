"""Fait ouvrir à Word les DOCX d'un moteur et ceux de la référence, dans la VM Windows.

Usage : python tests/read_with_word.py DOSSIER RÉFÉRENCE
Écrit dans DOSSIER/word/ ce que Word lit dans chacun (lectures.jsonl) et le PDF qu'il en tire. Se lance avec
scripts/phase4.py, une fois l'adaptateur COM retiré.
"""

import json
import shutil
import sys
import tempfile
from pathlib import Path

import pythoncom
import win32com.client
from installed_adapter import refuse_if_named_word
from probe_word import code

WD_ALERTS_NONE = 0
WD_DO_NOT_SAVE_CHANGES = 0
WD_EXPORT_FORMAT_PDF = 17
WD_STATISTIC_PAGES = 2


def main(output, reference):
    refuse_if_named_word()
    documents = {f"reference/{path.name}": path for path in sorted(reference.glob("*.docx"))}
    documents |= {path.relative_to(output).as_posix(): path for path in sorted(output.glob("serie-*/*.docx"))}
    read_by_word = output / "word"
    read_by_word.mkdir()
    # `Dispatch` se rattacherait au Word d'un autre programme.
    word = win32com.client.DispatchEx("Word.Application")
    try:
        # Word répond alors par une erreur à un document abîmé, au lieu de proposer de le réparer.
        word.DisplayAlerts = WD_ALERTS_NONE
        with (
            tempfile.TemporaryDirectory() as folder,
            open(read_by_word / "lectures.jsonl", "w", encoding="utf-8", newline="\n") as readings,
        ):
            for number, (name, path) in enumerate(documents.items()):
                # Comme l'application cliente, Word ne lit et n'écrit que sur le disque de la VM.
                source = Path(folder, f"{number}.docx")
                shutil.copy(path, source)
                reading = {"document": name} | read(word, source)
                # Écrite aussitôt : si Word se bloque plus loin, les lectures déjà faites restent.
                print(json.dumps(reading, ensure_ascii=False), file=readings, flush=True)
                if (pdf := source.with_suffix(".pdf")).exists():
                    kept = read_by_word / Path(name).with_suffix(".pdf")
                    kept.parent.mkdir(exist_ok=True)
                    shutil.copy(pdf, kept)
    finally:
        word.Quit(WD_DO_NOT_SAVE_CHANGES)


def read(word, source):
    """Donne le texte et le nombre de pages d'un document, ou l'erreur de Word, et en tire un PDF."""
    try:
        document = word.Documents.Open(str(source), False, True)  # ConfirmConversions, ReadOnly
        try:
            document.ExportAsFixedFormat(str(source.with_suffix(".pdf")), WD_EXPORT_FORMAT_PDF)
            return {"text": document.Content.Text, "pages": document.ComputeStatistics(WD_STATISTIC_PAGES)}
        finally:
            document.Close(WD_DO_NOT_SAVE_CHANGES)
    except pythoncom.com_error as error:
        return {"error": code((error.excepinfo or [None])[-1] or error.hresult)}


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(Path(sys.argv[1]), Path(sys.argv[2]))
