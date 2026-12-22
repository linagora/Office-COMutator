"""Application cliente de démonstration : un DOCX et un PDF par patient, en pilotant Word par COM.

Usage : python generate.py MODELE.docx PATIENTS.csv DOSSIER_DE_SORTIE
Ce fichier reste identique, octet pour octet, avec Word et avec sa substitution.
"""

import csv
import sys
from pathlib import Path

import win32com.client

WD_ALERTS_NONE = 0
WD_DO_NOT_SAVE_CHANGES = 0
WD_EXPORT_FORMAT_PDF = 17
WD_FIND_STOP = 0
WD_FORMAT_XML_DOCUMENT = 12
WD_REPLACE_ALL = 2


def main(template, patients, output_dir):
    template, output_dir = Path(template).resolve(), Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    with open(patients, encoding="utf-8", newline="") as file:
        rows = list(csv.DictReader(file))

    word = win32com.client.Dispatch("Word.Application")
    try:
        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        for row in rows:
            document = word.Documents.Open(str(template), False, True)  # ConfirmConversions, ReadOnly
            for field, value in row.items():
                find = document.Content.Find
                find.ClearFormatting()
                find.Replacement.ClearFormatting()
                # pywin32 ignore sans erreur tout argument placé après un argument omis : aucun ne l'est.
                find.Execute(
                    "{{%s}}" % field,
                    True,  # MatchCase
                    False,  # MatchWholeWord
                    False,  # MatchWildcards
                    False,  # MatchSoundsLike
                    False,  # MatchAllWordForms
                    True,  # Forward
                    WD_FIND_STOP,
                    False,  # Format
                    value,
                    WD_REPLACE_ALL,
                )
            output = output_dir / f"{row['nom']}_{row['prenom']}.docx"
            document.SaveAs2(str(output), WD_FORMAT_XML_DOCUMENT)
            document.ExportAsFixedFormat(str(output.with_suffix(".pdf")), WD_EXPORT_FORMAT_PDF)
            document.Close(WD_DO_NOT_SAVE_CHANGES)
    finally:
        word.Quit(WD_DO_NOT_SAVE_CHANGES)


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
