"""Réglages d'un modèle, que les moteurs gardent dans le DOCX produit."""

import zipfile

from checks import elements, read_parts, targets


def read_compatibility_mode(docx):
    """Renvoie le mode de compatibilité d'un DOCX, qui désigne une version de Word : « 15 » pour 2013 et les suivantes.

    Un DOCX qui n'en dit rien a le mode de Word 2007, « 12 ». S'il en donne plusieurs, ou si ses réglages sont
    introuvables, renvoie `None`.
    """
    modes = set()
    with zipfile.ZipFile(docx) as archive:
        parts = read_parts(archive, ".rels")
        settings = targets(parts, targets(parts, "")["officeDocument"]).get("settings")
        if settings and settings not in archive.namelist():
            # Word les trouve sous un nom qui n'a pas les mêmes majuscules, et les moteurs non.
            return None
        if settings:
            with archive.open(settings) as part:
                for name, _, attributes in elements(part):
                    if name == "compatSetting" and attributes.get("name") == "compatibilityMode":
                        modes.add(attributes.get("val"))
    match list(modes):
        case []:
            return "12"
        case [mode]:
            return mode
    return None
