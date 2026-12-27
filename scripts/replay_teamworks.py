"""Remplit des modèles avec les appels de Teamworks, par Word ou par l'adaptateur COM, dans la VM Windows.

Usage : python replay_teamworks.py DOSSIER word|onlyoffice|euro-office
Prend les modèles et leurs valeurs dans artifacts/replay/modeles/, et n'imprime rien. Avec un moteur, inscrit
l'adaptateur COM comme phase3.py, puis retire tout. Word lit ensuite chaque document. Se lance avec
scripts/replay-teamworks.sh. Voir docs/windows-setup.md.
"""

import shutil
import sys
from pathlib import Path

from phase1 import run, wait_for_word_to_exit
from phase3 import com_adapter
from phase4 import run_and_keep_documents, word

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tests"))
from installed_adapter import PROG_ID, ROOT, TYPING_CLIENT, refuse_if_named_word  # noqa: E402

TEMPLATES = ROOT / "artifacts" / "replay" / "modeles"


def main(output, program):
    # Word remplit les modèles, ou lit les documents d'un moteur.
    refuse_if_named_word()
    prepare, prog_id = (word, "Word.Application") if program == "word" else (com_adapter, PROG_ID)
    with prepare(output) as folder:
        if program == "word":
            shutil.rmtree(output, ignore_errors=True)
            output.mkdir()
        # Comme les autres applications clientes, celle-ci ne lit et n'écrit que sur le disque de la VM.
        templates, documents = shutil.copytree(TEMPLATES, folder / "modeles"), folder / "documents"
        documents.mkdir()
        trace = ROOT / "tests" / "trace_com.py", output / "appels-com.jsonl"
        command = *trace, TYPING_CLIENT, prog_id, templates, documents
        print(f"documents produits en {run_and_keep_documents(folder, output, *command):.1f} s", flush=True)
        wait_for_word_to_exit()
    run("lecture par Word", ROOT / "tests" / "read_with_word.py", output)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(Path(sys.argv[1]), sys.argv[2])
