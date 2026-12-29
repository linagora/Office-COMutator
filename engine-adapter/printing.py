"""Contrôle d'un modèle avant de l'enregistrer en PDF, ou d'y choisir des pages à imprimer.

Pour dessiner les pages d'un PDF, Word recalcule certains champs, cache le texte masqué et tient compte des
modifications suivies et des commentaires. Les moteurs dessinent le document tel qu'il est enregistré. Dans un
graphique, ils écrivent les nombres et les dates à l'américaine.
"""

import re
import xml.sax
import zipfile

from checks import OFF, Unsupported, contains, elements, field_type, is_date, read_parts, relations, targets

# Champs dont Word dessine le résultat enregistré, comme les moteurs, sauf dans un en-tête ou un pied de page.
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
# Seuls champs que Word et les moteurs dessinent de la même façon dans un en-tête ou un pied de page.
PRINTED_IN_HEADERS = re.compile(
    r"\s*((?i:PAGE|NUMPAGES)(\s+\\\*\s+((?i:MERGEFORMAT|Arabic)|ROMAN))*\s*|(?i:HYPERLINK)\s.*)", re.DOTALL
)


def check_template(docx):
    """Lève `Unsupported` si les moteurs dessinent, ou pourraient dessiner, ce modèle autrement que Word."""
    with zipfile.ZipFile(docx) as archive:
        links = read_parts(archive, ".rels")
        for name in printed_parts(archive):
            if any(kind == "chart" for _, kind, _ in relations(links, name)):
                raise Unsupported("PDF d'un modèle qui contient un graphique, dont le moteur changerait les nombres")
            with archive.open(name) as part:
                check_part(part)


def check_page_numbers(docx):
    """Lève `Unsupported` si les pages ne sont pas numérotées de 1 à n, en chiffres.

    Word choisit les pages à imprimer d'après leur numéro, que les moteurs ne donnent pas.
    """
    with zipfile.ZipFile(docx) as archive:
        body = targets(read_parts(archive, ".rels"), "")["officeDocument"]
        # Lire tout le XML d'un long document prend du temps.
        if not contains(archive, body, rb"pgNumType|oddPage|evenPage"):
            return
        sections = 0
        with archive.open(body) as part:
            for name, parent, attributes in elements(part):
                sections += name == "sectPr"
                if leaves_numbers(name, parent, attributes, sections == 1):
                    raise Unsupported("choix de pages dans un modèle qui ne les numérote pas de 1 à n, en chiffres")


def leaves_numbers(name, parent, attributes, is_first_section):
    """Dit si cet élément d'une section fait quitter à ses pages la suite 1, 2, 3."""
    if name == "type" and parent == "sectPr":
        # Pour commencer sur une page impaire, ou paire, Word saute un numéro s'il le faut.
        return attributes.get("val") in ("oddPage", "evenPage")
    if name != "pgNumType":
        return False
    starts = (None, "1") if is_first_section else (None,)
    is_decimal = attributes.get("fmt", "decimal") == "decimal" and "chapStyle" not in attributes
    return not is_decimal or attributes.get("start") not in starts


def printed_parts(archive):
    """Renvoie le nom des parties XML, sauf celles du glossaire : Word propose ces textes à la saisie."""
    return [name for name in archive.namelist() if name.endswith(".xml") and "/glossary/" not in name]


def read_printed_parts(archive, pattern, reader):
    """Fait lire à `reader` les parties dessinées qui contiennent ce motif."""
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
            reason = f"un champ que Word recalculerait, comme {example}"
        else:
            continue
        raise Unsupported(f"PDF d'un modèle qui contient {reason}")


def prints_as_saved(instruction, root):
    if root in ("hdr", "ftr"):
        return PRINTED_IN_HEADERS.fullmatch(instruction)
    return field_type(instruction) in PRINTED_AS_SAVED
