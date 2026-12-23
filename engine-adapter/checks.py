"""Contrôle des DOCX : un modèle avant de l'ouvrir, un document avant de le rendre.

Il se fait ici et non dans le proxy, car seul ce conteneur isolé lit le contenu des documents.
"""

import io
import os
import zipfile
from xml.parsers import expat

# Le corps désigne un en-tête ou un pied de page par l'identifiant de sa relation, et les notes par son type.
NOTES = {"footnoteReference": "footnotes", "endnoteReference": "endnotes"}
# Éléments qui relient les parties d'un DOCX entre elles, ou qui donnent leur type.
LINKS = {"Relationship", "Default", "Override", "headerReference", "footerReference", *NOTES}

# Contenus que les moteurs perdent ou changent, ou avec lesquels Word remplace autrement qu'eux.
UNSUPPORTED = {
    "altChunk": "un document importé",
    "subDoc": "un sous-document",
    "customXml": "un balisage XML personnalisé",
    "moveFrom": "un déplacement suivi",
    "moveTo": "un déplacement suivi",
    "ruby": "un guide phonétique",
    "bdo": "un sens d'écriture imposé",
    "dir": "un sens d'écriture imposé",
    "softHyphen": "un trait d'union conditionnel",
    "ptab": "une tabulation d'alignement",
    "pgNum": "un numéro de page d'un ancien format",
    "dayShort": "une date d'un ancien format",
    "dayLong": "une date d'un ancien format",
    "monthShort": "une date d'un ancien format",
    "monthLong": "une date d'un ancien format",
    "yearShort": "une date d'un ancien format",
    "yearLong": "une date d'un ancien format",
    "group": "un groupe verrouillé",
    "sdt": "un contrôle de contenu inséré ou supprimé en suivi des modifications",
    "tr": "un contrôle de contenu autour d'une ligne de tableau",
    "tc": "un contrôle de contenu autour d'une cellule de tableau",
    "hidden": "une ligne de tableau masquée",
    "cellIns": "une cellule de tableau insérée en suivi des modifications",
    "cellDel": "une cellule de tableau supprimée en suivi des modifications",
    "trackRevisions": "le suivi des modifications activé",
    "documentProtection": "une protection contre les modifications",
}
WORDPROCESSING = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
}
OFF = {"0", "false", "off"}


class Unsupported(Exception):
    """Le moteur ne rendrait pas le même document que Word. Le message dit pourquoi."""


def is_sound(docx):
    """Dit si c'est bien un DOCX, dont chaque partie est lisible, avec son corps et le texte auquel il renvoie.

    Lève `Unsupported` si le moteur en changerait le contenu.

    Les deux moteurs ouvrent sans erreur un DOCX abîmé, avec un document vide ou incomplet, et annoncent un
    enregistrement réussi quand la mémoire a manqué pour écrire le fichier.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(docx)) as archive:
            if archive.testzip():
                return False
            parts = {}
            for name in archive.namelist():
                if name.endswith((".xml", ".rels")):
                    with archive.open(name) as part:
                        parts[name] = read_links(part)
        body = targets(parts, "")["officeDocument"]
        types = {
            link.get("PartName") or link["Extension"]: link["ContentType"]
            for _, link in parts["[Content_Types].xml"][1:]
        }
        # Un modèle de Word (DOTX) ou un document à macros (DOCM) a le même contenu, mais un autre type.
        if not types.get(f"/{body}", types.get("xml", "")).endswith(".document.main+xml"):
            return False
        (root, _), *references = parts[body]
        linked = targets(parts, body)
        return root == "document" and all(linked[NOTES.get(name, link["id"])] in parts for name, link in references)
    except Unsupported:
        raise
    except Exception:  # Archive, compression, chiffrement, XML, relation absente : tout échec de lecture se vaut.
        return False


def read_links(part):
    """Lit tout le XML d'une partie. Renvoie le nom et les attributs de sa racine, puis de chaque élément de LINKS.

    Lève `Unsupported` si la partie contient un élément que le moteur changerait.
    """
    links, parents = [], [""]

    def start(name, attributes):
        space, _, name = name.rpartition(" ")
        if name in UNSUPPORTED and space in WORDPROCESSING:
            check_support(name, parents[-1], without_namespaces(attributes))
        if len(parents) == 1 or name in LINKS:
            links.append((name, without_namespaces(attributes)))
        parents.append(name)

    def end(name):
        parents.pop()

    parser = expat.ParserCreate(namespace_separator=" ")
    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.ParseFile(part)
    return links


def without_namespaces(attributes):
    return {name.rpartition(" ")[2]: value for name, value in attributes.items()}


def check_support(name, parent, attributes):
    """Refuse un élément de UNSUPPORTED, sauf si sa place ou ses attributs le rendent sans effet."""
    match name:
        case "sdt":
            supported = parent not in ("ins", "del")
        case "tr" | "tc":
            supported = parent != "sdtContent"
        case "hidden":
            supported = parent != "trPr" or attributes.get("val") in OFF
        case "trackRevisions":
            supported = attributes.get("val") in OFF
        case "documentProtection":
            supported = attributes.get("edit") != "trackedChanges" and attributes.get("enforcement", "0") in OFF
        case _:
            supported = False
    if not supported:
        raise Unsupported(f"le modèle contient {UNSUPPORTED[name]}")


def targets(parts, name):
    """Renvoie les parties auxquelles une partie est reliée, par identifiant et par type de relation."""
    folder, file = os.path.split(name)
    found = {}
    for _, relation in parts.get(os.path.join(folder, "_rels", file + ".rels"), [])[1:]:
        target = os.path.normpath(os.path.join("/", folder, relation["Target"])).lstrip("/")
        found[relation["Id"]] = found[relation["Type"].rpartition("/")[2]] = target
    return found
