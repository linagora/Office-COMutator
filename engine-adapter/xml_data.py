"""Données XML qu'un modèle contient à côté de son texte, comme celles de SharePoint.

Les moteurs les changent sans le dire : ils perdent par exemple tout ce qui suit un élément au nom accentué. Ils
reçoivent donc un simple numéro à la place de chacune, et le DOCX produit contient celles du modèle.
"""

import io
import re
import uuid
import zipfile

from checks import read_parts, relations, targets

NUMBER = re.compile(rb'<data number="(\d+)"')
# Le moteur en écrirait une aussi, mais sans les accolades que le format DOCX demande autour de l'identifiant.
NEW_PROPERTIES = (
    '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{%s}"/>'
)


def set_aside(docx):
    """Renvoie {partie: ce que le moteur lira à sa place} pour chaque donnée XML, puis ces données, par numéro.

    Chacune est donnée avec sa fiche, qui dit son identifiant et ses schémas.
    """
    stand_ins, data = {}, []
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        names = set(archive.namelist())
        parts = read_parts(archive, ".rels")
        for _, kind, name in relations(parts, targets(parts, "")["officeDocument"]):
            if kind == "customXml" and name in names - stand_ins.keys():
                stand_ins[name] = b'<data number="%d"/>' % len(data)
                properties = targets(parts, name).get("customXmlProps")
                new = NEW_PROPERTIES % str(uuid.uuid4()).upper()
                data.append((archive.read(name), archive.read(properties) if properties in names else new))
    return stand_ins, data


def put_back(docx, data):
    """Renvoie {partie: contenu} pour que le DOCX écrit par le moteur retrouve ces données et leurs fiches."""
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        names = [name for name in archive.namelist() if name.startswith("customXml/")]
        numbers = {name: NUMBER.match(archive.read(name)) for name in names}
    # Le moteur range et nomme ces parties à sa façon.
    renamed = {int(number[1]): name for name, number in numbers.items() if number}
    contents = {}
    for number, (content, properties) in enumerate(data):
        # Si le moteur a perdu ce numéro, l'enregistrement échoue, au lieu de rendre un DOCX incomplet sans le dire.
        name = renamed[number]
        contents |= {name: content, name.replace("item", "itemProps"): properties}
    return contents
