"""Compare les documents générés au modèle rempli : python3 tests/check_documents.py DOSSIER [--pdf]

Le DOCX doit être entier. Le texte doit être exactement celui du modèle, repères remplacés, dans
le corps, les en-têtes et les pieds. Une mention ajoutée par le moteur fait donc échouer le contrôle.
Avec --pdf, chaque document doit aussi exister en PDF, avec le même texte (macOS).
"""

import csv
import sys
from pathlib import Path

from docx_package import package_problems
from docx_text import W, parse, texts
from pdf_words import read_pdfs

FIXTURES = Path(__file__).resolve().parent.parent / "fixtures"
PATIENTS = FIXTURES / "patients.csv"
# Quand plusieurs applications clientes travaillent à la fois, chacune a ses patients.
APPLICATIONS = FIXTURES / "applications"
FOUR = [APPLICATIONS / f"{number}.csv" for number in range(1, 5)]
# « breve » n'en a qu'un, pour quitter avant les autres. « tuee » est tuée en plein travail.
SHORT, KILLED = APPLICATIONS / "breve.csv", APPLICATIONS / "tuee.csv"


def fill(text, row):
    for key, value in row.items():
        text = text.replace("{{%s}}" % key, value)
    return text


def docx_problems(path, row, template):
    if incomplete := list(package_problems(path)):
        yield from incomplete
        return

    expected = {part: [fill(line, row) for line in lines] for part, lines in template.items()}
    actual = texts(path)
    if actual != expected:
        extra = [line for part, lines in actual.items() for line in lines if line not in expected.get(part, [])]
        missing = [line for part, lines in expected.items() for line in lines if line not in actual.get(part, [])]
        yield f"texte différent du modèle rempli : en trop {extra}, manquant {missing}"

    parts = parse(path)
    body = parts["word/document.xml"].find(W + "body")
    names = {
        style.get(W + "styleId"): style.find(W + "name").get(W + "val")
        for style in parts["word/styles.xml"].iter(W + "style")
    }
    title = body.find(f"{W}p/{W}pPr/{W}pStyle")
    if title is None or names.get(title.get(W + "val"), "").lower() != "heading 1":
        yield "le titre a perdu son style"
    bold = [
        "".join("".join(run.itertext()) for run in paragraph.iter(W + "r") if run.find(f"{W}rPr/{W}b") is not None)
        for paragraph in body.iter(W + "p")
    ]
    if fill("{{prenom}} {{nom}}", row) not in bold:
        yield "le nom du patient n'est plus en gras"
    if [len(line.findall(W + "tc")) for line in body.findall(f"{W}tbl/{W}tr")] != [2, 2, 2]:
        yield "le tableau n'a plus 3 lignes de 2 cellules"


def pdf_problems(pdf, row, template):
    actual = [word.text for word in pdf.words]
    if actual != " ".join(fill(line, row) for line in template["word/document.xml"]).split():
        yield f"texte différent du modèle rempli : {' '.join(actual)}"


def check_application(folder, with_pdf):
    """Contrôle les documents d'une application cliente contre ses seuls patients. Son dossier porte leur nom."""
    return check(folder, with_pdf, APPLICATIONS / f"{folder.name}.csv")


def check(folder, with_pdf, patients=PATIENTS):
    """Donne les défauts de chaque document, attendu ou trouvé : {nom du fichier: [défauts]}."""
    with open(patients, encoding="utf-8", newline="") as file:
        rows = {f"{row['nom']}_{row['prenom']}": row for row in csv.DictReader(file)}
    template = texts(FIXTURES / "template.docx")
    checks = {".docx": docx_problems}
    if with_pdf:
        contents = read_pdfs(Path(folder).glob("*.pdf"))
        checks[".pdf"] = lambda path, *expected: pdf_problems(contents[path], *expected)
    defects = {}
    for suffix, problems in checks.items():
        found = {path.stem for path in Path(folder).glob("*" + suffix)}
        for name in sorted(found | set(rows)):
            path = Path(folder, name + suffix)
            if name not in found:
                defects[path.name] = ["absent"]
            elif name not in rows:
                defects[path.name] = ["jamais demandé"]
            else:
                try:
                    defects[path.name] = list(problems(path, rows[name], template))
                except Exception as error:
                    # Un fichier abîmé peut échouer n'importe où. Il ne doit pas empêcher de contrôler les autres.
                    defects[path.name] = [f"illisible : {type(error).__name__}"]
    return defects


def main(folder, with_pdf):
    defects = check(folder, with_pdf)
    if errors := [f"{name} : {defect}" for name, found in defects.items() for defect in found]:
        sys.exit("ÉCHEC\n" + "\n".join(errors))
    count = len({Path(name).stem for name in defects})
    print(f"{count}/{count} documents conformes{', PDF compris,' if with_pdf else ''} dans {folder}")


if __name__ == "__main__":
    if len(sys.argv) < 2 or sys.argv[2:] not in ([], ["--pdf"]):
        sys.exit(__doc__)
    main(sys.argv[1], with_pdf="--pdf" in sys.argv)
