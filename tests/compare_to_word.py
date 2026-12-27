"""Compare à la référence les documents d'un moteur : ce que Word y lit, et la place de chaque mot (macOS)."""

import json
import subprocess
from pathlib import Path

from pdf_words import read_pdfs

SIDE_BY_SIDE = Path(__file__).with_name("side_by_side.js")
ENGINES = {"onlyoffice": "ONLYOFFICE", "euro-office": "Euro-Office"}
# Soit 0,35 mm. Avec les deux moteurs, aucun mot n'est à plus de 0,72 pt de sa place dans la référence.
TOLERANCE_POINTS = 1
COUNTS = {"pages": "pages comptées", "tables": "tableaux comptés", "pictures": "images comptées"}


def compare(output, reference, with_docx):
    """Compare les documents de chaque série à ceux de même nom de la référence.

    Donne {« serie-1/Dupont_Marie.pdf »: (défauts, plus grand écart de place d'un mot, en points)}. Un DOCX se compare
    par ce que Word y a lu et par le PDF que Word en a tiré : voir read_with_word.py.
    """
    pdfs = {path.relative_to(output).as_posix(): path for path in sorted(output.glob("serie-*/*.pdf"))}
    readings = {}
    if with_docx:
        for path in sorted(output.glob("serie-*/*.docx")):
            name = path.relative_to(output)
            pdfs[name.as_posix()] = output / "word" / name.with_suffix(".pdf")
        readings = read_readings(output / "word")
    contents = read_pdfs(path for path in {*pdfs.values(), *reference.glob("*.pdf")} if path.exists())

    compared = {}
    for name, path in pdfs.items():
        defects, gap = [], None
        if name.endswith(".docx"):
            defects += reading_problems(readings.get(name), readings.get(f"reference/{Path(name).name}"))
        if not defects:
            defects, gap = compare_layout(contents.get(path), contents.get(reference / path.name))
        compared[name] = defects, gap
    return compared


def read_readings(folder):
    """Donne ce que Word a lu dans chaque document, d'après le fichier qu'écrit read_with_word.py."""
    if not (file := folder / "lectures.jsonl").exists():
        return {}
    return {one["document"]: one for one in map(json.loads, file.read_text(encoding="utf-8").splitlines())}


def reading_problems(reading, reference):
    """Compare ce que Word a lu dans un document à ce qu'il a lu dans celui de la référence."""
    if reading is None:
        yield "Word ne l'a pas lu"
    elif "error" in reading:
        yield f"Word ne l'ouvre pas : {reading['error']}"
    elif reference is None or "error" in reference:
        yield "Word n'a pas lu le document de la référence"
    else:
        for message in reading["messages"]:
            yield f"Word affiche un message en l'ouvrant : {message}"
        if reading["text"] != reference["text"]:
            yield "Word y lit un autre texte que dans la référence"
        for count, title in COUNTS.items():
            if reading[count] != reference[count]:
                yield f"{title} par Word : {reading[count]} au lieu de {reference[count]}"


def compare_layout(pdf, reference):
    """Compare les pages et la place de chaque mot. Donne les défauts, puis le plus grand écart de place, en points."""
    if pdf is None:
        return ["PDF absent ou illisible"], None
    if reference is None:
        return ["PDF de la référence absent ou illisible"], None
    if [word[:2] for word in pdf.words] != [word[:2] for word in reference.words]:
        return ["les mots, leur ordre ou leur page ne sont pas ceux de la référence"], None
    same_count = len(pdf.page_sizes) == len(reference.page_sizes)
    if not same_count or largest_gap(pdf.page_sizes, reference.page_sizes) > TOLERANCE_POINTS:
        return ["le nombre ou la taille des pages n'est pas celui de la référence"], None
    gap = max(word_gaps(pdf, reference), default=0)
    if gap > TOLERANCE_POINTS:
        return [f"un mot est à {gap:.1f} pt de sa place dans la référence".replace(".", ",")], gap
    return [], gap


def word_gaps(pdf, reference):
    """Donne l'écart entre la place de chaque mot et sa place dans la référence, en points."""
    return [largest_gap([word[2:]], [other[2:]]) for word, other in zip(pdf.words, reference.words)]


def largest_gap(rows, others):
    """Donne le plus grand écart entre deux tableaux de nombres, comparés case à case."""
    return max((abs(here - there) for row, other in zip(rows, others) for here, there in zip(row, other)), default=0)


def draw_side_by_side(folder, reference):
    """Met côte à côte dans une image, pour chaque patient, le PDF de la référence et ceux des moteurs déjà essayés."""
    for pdf in sorted(reference.glob("*.pdf")):
        columns = ["Word", pdf]
        for engine, title in ENGINES.items():
            if (path := folder / engine / "serie-1" / pdf.name).exists():
                columns += [title, path]
        image = folder / f"{pdf.stem}.png"
        subprocess.run(["osascript", "-l", "JavaScript", SIDE_BY_SIDE, image, *columns], check=True)
