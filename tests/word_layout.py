"""Contenu de chaque emplacement de template-emplacements.docx, pour comparer le service à Word.

Usage : python3 tests/word_layout.py DOSSIER
Relit les documents que probe_word.py a remplis avec Word, un par valeur, et enregistre leur contenu dans
word_layout.jsonl. scripts/phase1.sh le fait.
"""

import itertools
import json
import sys
from pathlib import Path

from docx_text import W, parse

LAYOUT = Path(__file__).with_suffix(".jsonl")
VALUES = ("Dupont", "un^pdeux", "^p", "un^p^pdeux", "", "a^&b")
# Valeurs que le service refuse à certains emplacements, faute d'y obtenir le même document que Word.
SEVERAL_PARAGRAPHS = {"un^pdeux", "^p", "un^p^pdeux"}
REFUSED_VALUES = {
    place: values
    for places, values in {
        "bord_de_lien, bord_de_controle, controle_verrouille, texte_masque": {*VALUES},
        "liste_deroulante, texte_d_attente, insertion_surlignee, apres_formule": {*VALUES},
        "controle, controle_partiel, controles_imbriques, texte_brut, date, liste_modifiable": SEVERAL_PARAGRAPHS
        | {""},
        "controle_bloc": {""},
        "mises_en_forme, correcteur, signet, insertion, suppression, insertion_partielle": {"a^&b"},
        "l'apostrophe, une espace, trait-d-union": {"a^&b"},
    }.items()
    for place in places.split(", ")
}

MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
TITLE = "CAS-"
CHARACTERS = {"tab": "\t", "br": "\v", "noBreakHyphen": "\u2011"}
CONTAINERS = {"hyperlink": "lien", "sdt": "contrôle", "fldSimple": "champ", "ins": "insertion", "del": "suppression"}
SWITCHES = ("b", "i", "strike", "caps", "vanish")
SETTINGS = (("rFonts", "ascii"), ("color", "val"), ("sz", "val"), ("highlight", "val"), ("u", "val"))


def describe(docx):
    """Renvoie {emplacement: lignes}, une ligne par paragraphe : ses réglages, puis son texte et sa mise en forme."""
    parts = parse(docx)
    styles = {
        style.get(W + "styleId"): style.find(W + "name").get(W + "val").lower()
        for style in parts["word/styles.xml"].iter(W + "style")
    }
    lines, fields = [], []

    def setting(paragraph, path, attribute="val"):
        element = paragraph.find(f"{W}pPr/{W}" + f"/{W}".join(path.split("/")))
        value = None if element is None else element.get(W + attribute)
        return "" if value in (None, "0", "left") else f", {path}={value}"

    def read(element, marks, text):
        """Ajoute à `text` chaque caractère d'un élément, avec ses marques."""
        tag = element.tag.removeprefix(W)
        if tag == "p":
            text = []
            read_children(element, marks, text)
            groups = itertools.groupby(text, key=lambda pair: pair[0])
            texts = [(" ".join(kind), "".join(character for _, character in group)) for kind, group in groups]
            lines.append(
                styles.get(setting(element, "pStyle").rpartition("=")[2], "normal")
                + setting(element, "numPr/numId")
                + setting(element, "spacing", "before")
                + setting(element, "ind", "left")
                + setting(element, "jc")
                + " | "
                + "".join(f"<{kind}>{words}</>" if kind else words for kind, words in texts)
            )
        elif tag == "r":
            read_children(element, marks + run_marks(element), text)
        elif tag == "fldChar":
            kind = element.get(W + "fldCharType")
            if kind == "begin":
                fields.append("")
            elif kind == "separate":
                # Un lien qui s'étend sur plusieurs paragraphes devient un champ dans Word, et plusieurs liens ici.
                fields[-1] = "lien" if "HYPERLINK" in fields[-1] else "champ"
            else:
                fields.pop()
        elif tag == "instrText":
            fields[-1] += element.text
        elif tag in ("t", "delText", MATH + "t") or tag in CHARACTERS:
            if all(field in ("lien", "champ") for field in fields):
                marks = ["formule"] if tag == MATH + "t" else marks + fields
                text += [(marks, character) for character in CHARACTERS.get(tag, element.text or "")]
        elif not tag.endswith(("Pr", "Fallback")):
            read_children(element, marks + [CONTAINERS[tag]] if tag in CONTAINERS else marks, text)

    def read_children(element, marks, text):
        for child in element:
            read(child, marks, text)

    read(parts["word/document.xml"], [], [])
    places = {}
    for line in lines:
        if line.startswith(f"normal | {TITLE}"):
            place = places[line.partition(TITLE)[2]] = []
        else:
            place.append(line)
    return places


def run_marks(run):
    """Renvoie la mise en forme propre à un morceau de texte."""
    switches = [
        name
        for name in SWITCHES
        for mark in run.iterfind(f"{W}rPr/{W}{name}")
        if mark.get(W + "val") not in ("0", "false")
    ]
    settings = [
        f"{name}={value.lower()}"
        for name, attribute in SETTINGS
        for mark in run.iterfind(f"{W}rPr/{W}{name}")
        if (value := mark.get(W + attribute)) not in (None, "auto", "none", "000000")
    ]
    return switches + settings


def main(folder):
    with open(Path(folder, "emplacements.jsonl"), encoding="utf-8") as file:
        answers = [json.loads(line) for line in file]
    contents = {value: describe(Path(folder, f"emplacements-{number}.docx")) for number, value in enumerate(VALUES)}
    with open(LAYOUT, "w", encoding="utf-8") as file:
        for answer in answers:
            answer["content"] = contents[answer["value"]][answer["place"]]
            file.write(json.dumps(answer, ensure_ascii=False) + "\n")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
