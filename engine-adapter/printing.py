"""Contrôle d'un modèle avant de l'enregistrer en PDF.

À l'impression, Word recalcule certains champs, cache le texte masqué et tient compte des modifications suivies et des
commentaires. Les moteurs impriment le document tel qu'il est enregistré. Ils ne donnent pas non plus le texte des
groupes de dessins, que rien ne permet donc de contrôler.
"""

import re
import zipfile

from checks import OFF, Unsupported, elements, field_type, is_date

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
        for name in archive.namelist():
            # Le glossaire garde des textes que Word propose à la saisie : ils ne s'impriment pas.
            if name.endswith(".xml") and "/glossary/" not in name:
                with archive.open(name) as part:
                    check_part(part)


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
        elif name == "txbxContent" and attributes["grouped"]:
            # Un symbole que le moteur ne sait pas dessiner y sortirait faux, sans erreur.
            reason = "une zone de texte dans un groupe de dessins ou une zone de dessin"
        else:
            continue
        raise Unsupported(f"PDF d'un modèle qui contient {reason}")


def prints_as_saved(instruction, root):
    if root in ("hdr", "ftr"):
        return PRINTED_IN_HEADERS.fullmatch(instruction)
    return field_type(instruction) in PRINTED_AS_SAVED
