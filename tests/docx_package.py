"""Contrôle qu'un DOCX est entier, avec la seule bibliothèque standard.

Un DOCX est une archive, faite de parties. Des relations, écrites dans les parties `.rels`, mènent de l'une à l'autre.
"""

import posixpath
import zipfile
from urllib.parse import unquote

from docx_text import parse

CONTENT_TYPES = "[Content_Types].xml"
# Espace de noms des éléments de cette partie.
TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
# Espace de noms des attributs qui citent une relation, comme `r:id` et `r:embed`.
CITATIONS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def package_problems(path):
    """Dit ce qui manque dans un DOCX : une partie, son type ou une relation. Lève une erreur s'il est illisible."""
    trees = parse(path)
    with zipfile.ZipFile(path) as package:
        names = set(package.namelist())
    extensions = {item.get("Extension").lower() for item in trees[CONTENT_TYPES].iter(TYPES + "Default")}
    typed = {item.get("PartName")[1:] for item in trees[CONTENT_TYPES].iter(TYPES + "Override")}
    for name in sorted(names - typed - {CONTENT_TYPES}):
        if name.rpartition(".")[2].lower() not in extensions:
            yield f"{name} : sans type déclaré"

    relations = {name: list(tree) for name, tree in trees.items() if name.endswith(".rels")}
    reached = {target(name, relation) for name, found in relations.items() for relation in found if internal(relation)}
    for name in sorted((typed | reached) - names):
        yield f"{name} : partie absente"
    for name in sorted(names - reached - relations.keys() - {CONTENT_TYPES}):
        yield f"{name} : aucune relation n'y mène"
    for name in sorted(trees.keys() - relations.keys()):
        folder, file = posixpath.split(name)
        known = {relation.get("Id") for relation in relations.get(f"{folder}/_rels/{file}.rels", [])}
        for identifier in sorted(cited(trees[name]) - known):
            yield f"{name} : la relation {identifier} n'existe pas"


def internal(relation):
    """Dit si une relation mène à une autre partie, et non à une adresse extérieure comme celle d'un lien."""
    return relation.get("TargetMode") != "External"


def target(name, relation):
    """Donne la partie où mène une relation, écrite dans la partie `.rels` de ce nom."""
    # Le chemin part du dossier de la partie d'origine, ou de la racine s'il commence par « / ». Il s'écrit comme une
    # adresse web, où un espace devient « %20 ».
    origin = posixpath.dirname(posixpath.dirname(name))
    return posixpath.normpath(posixpath.join("/", origin, unquote(relation.get("Target")))).lstrip("/")


def cited(tree):
    """Donne les identifiants des relations qu'une partie cite."""
    return {value for item in tree.iter() for name, value in item.items() if name.startswith(CITATIONS) and value}
