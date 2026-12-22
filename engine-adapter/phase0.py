"""Phase 0 : produit un DOCX par ligne de CSV, sans COM.

Usage : python3 phase0.py MODELE.docx PATIENTS.csv DOSSIER_DE_SORTIE
Le journal ne contient que des numéros, des nombres d'occurrences et des durées.
"""

import csv
import json
import re
import sys
import time
from pathlib import Path

from docbuilder_engine import render


def main(template, patients, output_dir):
    with open(patients, encoding="utf-8", newline="") as file:
        rows = list(csv.DictReader(file))
    for number, row in enumerate(rows, start=1):
        name = "_".join(re.sub(r"[^\w-]", "-", row[key]) for key in ("nom", "prenom"))
        started = time.monotonic()
        found = render(template, Path(output_dir, f"{name}.docx"), [("{{%s}}" % key, value) for key, value in row.items()])
        duration = round((time.monotonic() - started) * 1000)
        print(json.dumps({"document": number, "occurrences": dict(zip(row, found)), "ms": duration}), flush=True)


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
