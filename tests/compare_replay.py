"""Compare à ceux de Word les documents d'un moteur, remplis avec les appels de Teamworks (macOS).

Usage : python3 tests/compare_replay.py DOSSIER RÉFÉRENCE MODÈLES
Prend dans MODÈLES/valeurs.json le nom des documents attendus. Échoue si Word n'a pas lu dans chacun le texte, les pages,
les tableaux et les images de la référence, ou s'il a affiché un message en l'ouvrant. Les mots déplacés et la perte de
la ligne vide de la fin sont seulement notés, dans DOSSIER/releve.md.
"""

import json
import sys
from pathlib import Path

from compare_to_word import TOLERANCE_POINTS, compare_layout, read_readings, reading_problems, word_gaps
from pdf_words import read_pdfs

COLUMNS = (
    "Document",
    "Pages",
    "Tableaux",
    "Images",
    "Mots",
    f"Mots déplacés de plus de {TOLERANCE_POINTS} pt",
    "Plus grand écart (pt)",
    "Ligne vide de la fin perdue",
)


def compare(output, reference, names):
    """Écrit le relevé, et donne les défauts des documents de ces noms."""
    readings, references = read_readings(output), read_readings(reference)
    pdfs = {name: [folder / Path(name).with_suffix(".pdf") for folder in (output, reference)] for name in names}
    contents = read_pdfs(path for pair in pdfs.values() for path in pair if path.exists())
    defects, rows = [], [COLUMNS, ["---"] * len(COLUMNS)]
    for name in names:
        found, cells = compare_document(readings.get(name), references.get(name), *map(contents.get, pdfs[name]))
        defects += [f"{name} : {defect}" for defect in found]
        rows.append([name, *cells])
    table = [f"| {' | '.join(map(str, row))} |" for row in rows]
    report = [f"# Appels de Teamworks : {output.name} comparé à Word", "", *table, ""]
    (output / "releve.md").write_text("\n".join(report), encoding="utf-8")
    return defects


def compare_document(reading, reference, pdf, reference_pdf):
    """Donne les défauts d'un document, puis sa ligne du relevé, sans son nom."""
    # Écart accepté, que donne la matrice de compatibilité.
    texts = [one.get("text") if one else None for one in (reading, reference)]
    last_line_lost = None not in texts and texts[0] + "\r" == texts[1]
    defects = list(reading_problems(reading | {"text": reference["text"]} if last_line_lost else reading, reference))
    if not defects:
        defects, gap = compare_layout(pdf, reference_pdf)
        if gap is not None:
            # Il n'y a pas d'autre défaut qu'un mot déplacé : c'est un écart à noter.
            moved = sum(one > TOLERANCE_POINTS for one in word_gaps(pdf, reference_pdf))
            # Les pages sont celles du PDF : Word en annonce parfois moins.
            counts = [len(pdf.page_sizes), reading["tables"], reading["pictures"], len(pdf.words), moved]
            return [], [*counts, f"{gap:.1f}".replace(".", ","), "oui" if last_line_lost else "non"]
    return defects, ["non conforme"] + ["?"] * (len(COLUMNS) - 2)


def main(output, reference, templates):
    defects = compare(output, reference, json.loads((templates / "valeurs.json").read_text(encoding="utf-8")))
    print((output / "releve.md").read_text(encoding="utf-8"))
    if defects:
        sys.exit("\n".join(defects))


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*map(Path, sys.argv[1:]))
