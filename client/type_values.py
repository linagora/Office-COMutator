"""Application cliente d'essai : remplit plusieurs modèles à la suite, en tapant chaque valeur à la place de son repère.

Usage : python type_values.py NOM_DEMANDÉ DOSSIER_DES_MODÈLES DOSSIER_DE_SORTIE
Le dossier des modèles contient aussi valeurs.json : {"lettre.doc": {"{NOM}": "Dupont", "{VILLE}": "Brest"}}.
Écrit pour ce projet, ce programme fait à Word les mêmes appels que Teamworks (https://github.com/Noethys/Teamworks),
dans le même ordre, sauf l'impression.
"""

import contextlib
import json
import sys
from pathlib import Path

import pythoncom
import win32com.client

WD_DO_NOT_SAVE_CHANGES = 0
WD_STORY = 6


def main(prog_id, templates, output):
    values = json.loads(Path(templates, "valeurs.json").read_text(encoding="utf-8"))
    word = win32com.client.Dispatch(prog_id)
    word.Visible = False
    document = None
    try:
        for template, replacements in values.items():
            # Avec cette barre, et non celle de Windows, comme Teamworks.
            word.Documents.Add(f"{templates}/{template}")
            document = word.ActiveDocument
            # Teamworks règle cet objet `Find`, mais cherche avec un autre.
            document.Content.Find.Format = True
            for placeholder, value in replacements.items():
                word.Selection.HomeKey(Unit=WD_STORY)
                find = word.Selection.Find
                find.Text = placeholder
                while word.Selection.Find.Execute():
                    word.Selection.TypeText(Text=value)
            document.SaveAs(f"{output}/{template}")
            document.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
    finally:
        # Déjà fermé si tout s'est bien passé : comme Teamworks, ignore alors l'erreur de Word.
        with contextlib.suppress(pythoncom.com_error, AttributeError):
            document.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        word.Quit()


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
