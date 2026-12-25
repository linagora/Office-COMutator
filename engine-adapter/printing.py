"""Contrôle d'un modèle avant de l'enregistrer en PDF.

À l'impression, Word recalcule certains champs, cache le texte masqué et tient compte des modifications suivies et des
commentaires. Les moteurs impriment le document tel qu'il est enregistré. Dans un graphique, ils écrivent les nombres et
les dates à l'américaine.
"""

import re
import xml.sax
import zipfile

from checks import OFF, Unsupported, contains, elements, field_type, is_date, read_parts, relations

# Champs dont Word imprime le résultat enregistré, comme les moteurs, sauf dans un en-tête ou un pied de page.
PRINTED_AS_SAVED = {
    "=",
    "ADDRESSBLOCK",
    "AUTHOR",
    "BIBLIOGRAPHY",
    "CITATION",
    "COMMENTS",
    "COMPARE",
    "CREATEDATE",
    "DATABASE",
    "DOCPROPERTY",
    "EDITTIME",
    "FILENAME",
    "FILESIZE",
    "FILLIN",
    "FORMCHECKBOX",
    "FORMTEXT",
    "GREETINGLINE",
    "HYPERLINK",
    "IF",
    "INCLUDEPICTURE",
    "INCLUDETEXT",
    "INDEX",
    "INFO",
    "KEYWORDS",
    "LASTSAVEDBY",
    "LINK",
    "MERGEFIELD",
    "MERGEREC",
    "MERGESEQ",
    "NEXT",
    "NUMCHARS",
    "NUMWORDS",
    "QUOTE",
    "REVNUM",
    "SUBJECT",
    "TEMPLATE",
    "TITLE",
    "TOA",
    "TOC",
    "USERADDRESS",
    "USERINITIALS",
    "USERNAME",
}
# Seuls champs que Word et les moteurs impriment de la même façon dans un en-tête ou un pied de page.
PRINTED_IN_HEADERS = re.compile(
    r"\s*((?i:PAGE|NUMPAGES)(\s+\\\*\s+((?i:MERGEFORMAT|Arabic)|ROMAN))*\s*|(?i:HYPERLINK)\s.*)", re.DOTALL
)


def check_template(docx):
    """Lève `Unsupported` si les moteurs impriment, ou pourraient imprimer, ce modèle autrement que Word."""
    with zipfile.ZipFile(docx) as archive:
        links = read_parts(archive, ".rels")
        for name in printed_parts(archive):
            if any(kind == "chart" for _, kind, _ in relations(links, name)):
                raise Unsupported("PDF d'un modèle qui contient un graphique, dont le moteur changerait les nombres")
            with archive.open(name) as part:
                check_part(part)


def printed_parts(archive):
    """Renvoie le nom des parties XML, sauf celles du glossaire : Word propose ces textes à la saisie."""
    return [name for name in archive.namelist() if name.endswith(".xml") and "/glossary/" not in name]


def read_printed_parts(archive, pattern, reader):
    """Fait lire à `reader` les parties imprimées qui contiennent ce motif."""
    for name in printed_parts(archive):
        # Lire tout le XML d'un long document prend du temps.
        if contains(archive, name, pattern):
            with archive.open(name) as part:
                xml.sax.parse(part, reader)


def check_part(part):
    root = None
    for name, _, attributes in elements(part):
        root = root or name
        if name in ("ins", "del") or name.endswith("Change"):
            reason = "une modification suivie"
        elif name == "commentReference":
            reason = "un commentaire"
        elif name in ("vanish", "specVanish") and attributes.get("val") not in OFF:
            reason = "un texte masqué"
        elif name == "field" and not prints_as_saved(attributes["instr"], root):
            code = attributes["instr"]
            # Le code d'un champ peut commencer par le nom d'un signet, que le message ne doit pas citer.
            example = field_type(code) if is_date(code) else "REF ou SEQ"
            reason = f"un champ que Word recalcule à l'impression, comme {example}"
        else:
            continue
        raise Unsupported(f"PDF d'un modèle qui contient {reason}")


def prints_as_saved(instruction, root):
    if root in ("hdr", "ftr"):
        return PRINTED_IN_HEADERS.fullmatch(instruction)
    return field_type(instruction) in PRINTED_AS_SAVED
