"""Contrôle des fichiers : un modèle avant de l'ouvrir, un DOCX ou un PDF avant de le rendre.

Les deux moteurs ouvrent sans erreur un DOCX abîmé, avec un document vide ou incomplet, et annoncent un enregistrement
réussi quand la mémoire a manqué pour écrire le fichier. Le contrôle se fait ici et non dans le proxy, car seul ce
conteneur isolé lit le contenu des documents.
"""

import io
import math
import os
import re
import sys
import zipfile
from xml.parsers import expat

# Le corps désigne un en-tête ou un pied de page par l'identifiant de sa relation, et les notes par son type.
NOTES = {"footnoteReference": "footnotes", "endnoteReference": "endnotes"}
# Éléments qui relient les parties d'un DOCX entre elles, ou qui donnent leur type.
LINKS = {"Relationship", "Default", "Override", "headerReference", "footerReference", *NOTES}
# Type du corps d'un document, d'un modèle, et de ceux qui peuvent contenir des macros. Rien d'autre ne les distingue.
KINDS = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml": "docx",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml": "dotx",
    "application/vnd.ms-word.document.macroEnabled.main+xml": "docm",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml": "dotm",
}

# Contenus que les moteurs perdent ou changent, que Word met à jour, ou avec lesquels il remplace autrement qu'eux.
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
    "dataBinding": "un contrôle de contenu lié à une propriété ou à des données XML",
    "updateFields": "le réglage qui met à jour tous les champs à l'ouverture",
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
# Champs que Word met à jour en ouvrant le DOCX produit comme en ouvrant le modèle, avec la même valeur.
DATE_FIELDS = {"DATE", "TIME"}
NAMESPACES = {
    "http://schemas.openxmlformats.org/package/2006/content-types",
    "http://schemas.openxmlformats.org/package/2006/relationships",
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
    # Contrôle de texte enrichi lié à des données XML.
    "http://schemas.microsoft.com/office/word/2012/wordml",
}
# Les moteurs reconnaissent un élément à son préfixe, et non à son espace de noms comme Word.
PREFIXES = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
    "http://purl.oclc.org/ooxml/wordprocessingml/main": "w",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
    "http://purl.oclc.org/ooxml/officeDocument/relationships": "r",
    "http://schemas.openxmlformats.org/officeDocument/2006/math": "m",
    "http://purl.oclc.org/ooxml/officeDocument/math": "m",
    "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
    "http://purl.oclc.org/ooxml/drawingml/main": "a",
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": "wp",
    "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing": "wp",
    "http://schemas.openxmlformats.org/drawingml/2006/diagram": "dgm",
    "http://purl.oclc.org/ooxml/drawingml/diagram": "dgm",
    "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
    "urn:schemas-microsoft-com:vml": "v",
}
# Seuls contenus que les moteurs lisent dans un bloc qui en donne plusieurs versions, ou dont ils ne perdent que la
# mise en forme.
SAFE_ALTERNATES = {"drawing", "pict", "numFmt", "rFonts"}
# Premiers octets des images que les deux moteurs gardent : PNG, JPEG, GIF, WMF, EMF, et BMP sans compression dont
# l'en-tête a la taille la plus courante, 40 octets.
KEPT_PICTURES = re.compile(
    rb"\x89PNG|\xff\xd8\xff|GIF8|\xd7\xcd\xc6\x9a|\x01\0\x09\0|\x01\0\0\0.{36} EMF"
    rb"|BM.{12}\x28\0\0\0.{12}[\0\3]\0\0\0",
    re.DOTALL,
)
# Premiers octets d'un XML, comme un SVG : une marque d'encodage peut-être, puis « < ».
XML_START = re.compile(rb"(\xef\xbb\xbf|\xff\xfe|\xfe\xff)?[\0\s]*<")
# Au-delà, les moteurs perdent sans le dire l'élément, et tout ce qui le suit dans la partie.
MAX_NESTED_ELEMENTS = 256
OFF = {"0", "false", "off"}


class Unsupported(Exception):
    """Le moteur ne rendrait pas le même document que Word.

    Dit pourquoi et, pour un PDF refusé faute d'une police, donne toutes celles qui manquent.
    """


class TooLarge(Exception):
    """Les parties du document dépassent ensemble la taille permise."""


def is_sound_pdf(pdf):
    """Dit si c'est bien un PDF entier. Sa fin donne la position d'un objet, qu'un morceau perdu aurait décalé."""
    end = re.search(rb"startxref\s(\d+)\s%%EOF\s$", pdf[-100:])
    return bool(pdf.startswith(b"%PDF-") and end and re.compile(rb"\d+ \d+ obj\s").match(pdf, int(end[1])))


def count_pages(pdf):
    """Compte les pages d'un PDF, que les deux moteurs y décrivent en clair."""
    return len(re.findall(rb"/Type\s*/Page\b", pdf))


def read_kind(docx, max_size=math.inf):
    """Renvoie « docx », « dotx », « docm » ou « dotm » selon le type du corps.

    Renvoie `None` si ce n'en est pas un, ou s'il y manque une partie lisible, le corps ou un texte auquel il renvoie.
    Lève `Unsupported` si le moteur en changerait le contenu, et `TooLarge` si, une fois décompressé, il dépasse
    `max_size` octets.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(docx)) as archive:
            check_parts(archive, max_size)
            parts = read_parts(archive, ".xml", ".rels")
            body = targets(parts, "")["officeDocument"]
            types = {
                link.get("PartName") or link["Extension"]: link["ContentType"]
                for _, link in parts["[Content_Types].xml"][1:]
            }
            kind = KINDS[types.get(f"/{body}") or types["xml"]]
            check_relations(archive, parts)
        (root, _), *references = parts[body]
        linked = targets(parts, body)
        is_whole = all(linked[NOTES.get(name, link["id"])] in parts for name, link in references)
        return kind if root == "document" and is_whole else None
    except (Unsupported, TooLarge):
        raise
    except Exception:  # Archive, compression, chiffrement, XML, relation absente : tout échec de lecture se vaut.
        return None


def check_parts(archive, max_size):
    """Lit chaque partie jusqu'à sa vraie fin, que l'archive cacherait en annonçant une taille plus petite.

    Lève `TooLarge` si, une fois décompressées, elles dépassent ensemble `max_size` octets.
    """
    # Le moteur les écrit en mémoire, où une partie prend de la place même vide.
    total = 4096 * len(archive.infolist())
    if total > max_size:
        raise TooLarge
    # Comme Word, qui ne fait pas la différence entre « word/a.xml » et « Word\.\A.xml ». Les moteurs en liraient une.
    names = [full_name(part.filename.replace("\\", "/")).lower() for part in archive.infolist() if not part.is_dir()]
    if len(set(names)) < len(names):
        raise zipfile.BadZipFile
    for part in archive.infolist():
        # Les autres compressions, que le format DOCX exclut, peuvent remplir la mémoire dès le premier bloc.
        if part.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise zipfile.BadZipFile
        announced, part.file_size = part.file_size, sys.maxsize
        size = 0
        with archive.open(part) as content:
            while block := content.read(65536):
                size += len(block)
                if total + size > max_size:
                    raise TooLarge
        if size != announced:
            raise zipfile.BadZipFile
        total += size


def read_parts(archive, *endings):
    """Renvoie {partie: sa racine et ses liens, donnés par `read_links`}."""
    parts = {}
    for name in archive.namelist():
        if name.endswith(endings):
            with archive.open(name) as part:
                parts[name] = read_links(part)
    return parts


def read_links(part):
    """Lit tout le XML d'une partie. Renvoie le nom et les attributs de sa racine, puis de chaque élément de LINKS.

    Lève `Unsupported` si la partie contient un élément que le moteur changerait.
    """
    links = []
    for name, parent, attributes in elements(part):
        if parent in ("Choice", "Fallback") and name not in SAFE_ALTERNATES:
            raise Unsupported("le modèle contient du texte en plusieurs versions, comme un emoji du panneau de Windows")
        if name == "field":
            check_field(attributes)
        elif name in UNSUPPORTED:
            check_support(name, parent, attributes)
        if not parent or name in LINKS:
            links.append((name, attributes))
    return links


def elements(part):
    """Lit tout le XML d'une partie et donne le nom, le parent et les attributs de chaque élément de NAMESPACES.

    Un champ, simple ou composé, est donné à sa fin sous le nom « field ». Ses attributs disent aussi son code, `instr`,
    avec celui d'un champ imbriqué entre accolades, le texte de son résultat, `result`, et s'il est dans une zone de
    texte, `boxed`.
    Lève `Unsupported` devant un nom sans le préfixe que les moteurs attendent, une image seulement liée à un fichier ou
    trop d'éléments imbriqués. Lève `ValueError` devant une DTD.
    """
    found, parents, fields = [], [""], []

    def end_field():
        field = fields.pop()
        found.append(("field", parents[-1], {"result": "", **field, "boxed": "txbxContent" in parents}))
        if fields and "result" not in fields[-1]:
            fields[-1]["instr"] += "{%s}" % field["instr"]

    def start(name, attributes):
        if len(parents) > MAX_NESTED_ELEMENTS:
            raise Unsupported(f"le modèle contient plus de {MAX_NESTED_ELEMENTS} éléments XML imbriqués")
        space, name = split_name(name)
        attributes = {split_name(key)[1]: value for key, value in attributes.items()}
        if "ProcessContent" in attributes:
            raise Unsupported("le modèle contient du texte dans un balisage étranger à Word")
        if name in ("blip", "imagedata") and is_only_linked(attributes):
            raise Unsupported("le modèle contient une image seulement liée à un fichier, que le moteur perdrait")
        if space in NAMESPACES:
            found.append((name, parents[-1], attributes))
            match name, attributes.get("fldCharType"):
                case "fldSimple", _:
                    fields.append({**attributes, "result": ""})
                case "fldChar", "begin":
                    fields.append({**attributes, "instr": ""})
                case "fldChar", "separate" if fields:
                    fields[-1]["result"] = ""
                case "fldChar", "end" if fields:
                    end_field()
        parents.append(name)

    def end(name):
        if parents.pop() == "fldSimple" and split_name(name)[0] in NAMESPACES:
            end_field()

    def text(content):
        if not fields:
            return
        if parents[-1] in ("instrText", "delInstrText"):
            fields[-1]["instr"] += content
        elif parents[-1] in ("t", "delText") and "result" in fields[-1]:
            fields[-1]["result"] += content

    def doctype(*_):
        raise ValueError("Word refuse toute DTD. Les moteurs perdraient le texte de ses entités.")

    parser = expat.ParserCreate(namespace_separator=" ")
    parser.namespace_prefixes = True
    parser.StartElementHandler, parser.EndElementHandler, parser.CharacterDataHandler = start, end, text
    parser.StartDoctypeDeclHandler = doctype
    content = True
    while content:
        content = part.read(65536)
        parser.Parse(content, not content)
        yield from found
        found.clear()


def is_only_linked(attributes):
    """Dit si une image, d'un dessin récent ou ancien, donne l'adresse d'un fichier sans en avoir de copie."""
    linked, copied = (map(attributes.get, names) for names in (("link", "href", "src"), ("embed", "id", "pict")))
    return any(linked) and not any(copied)


def split_name(name):
    """Sépare l'espace de noms et le nom d'un élément ou d'un attribut, que le lecteur de XML donne d'un seul tenant.

    Lève `Unsupported` si le préfixe, qui les suit, n'est pas celui que les moteurs attendent.
    """
    if " " not in name:
        return "", name
    space, name, prefix = [*name.split(" "), ""][:3]
    if prefix != PREFIXES.get(space, prefix):
        raise Unsupported(f"le modèle n'emploie pas le préfixe XML habituel, « {PREFIXES[space]} »")
    return space, name


def field_type(instruction):
    """Renvoie le type d'un champ, comme « DATE » pour « date \\@ "d MMMM" »."""
    return re.match(r'\s*(=|[^\s\\"{}]*)', instruction)[1].upper()


def is_date(instruction):
    return field_type(instruction) in DATE_FIELDS


def check_field(field):
    """Refuse un champ dont Word ne montrerait pas le même texte dans le DOCX produit que dans le modèle."""
    code, kind = field["instr"], field_type(field["instr"])
    if kind == "DOCVARIABLE":
        reason = "un champ DOCVARIABLE, dont le moteur perdrait la variable"
    elif kind == "SAVEDATE" or field.get("dirty", "0") not in OFF:
        reason = "un champ que Word met à jour à l'ouverture, comme SAVEDATE"
    elif any(map(is_date, code.split("{")[1:])):
        reason = "une date dans le code d'un autre champ, que Word peut mettre à jour avec elle"
    elif is_date(code) and field.get("fldLock", "0") not in OFF:
        reason = "une date verrouillée, que le moteur déverrouillerait"
    else:
        return
    raise Unsupported(f"le modèle contient {reason}")


def check_support(name, parent, attributes):
    """Refuse un élément de UNSUPPORTED, sauf si sa place ou ses attributs le rendent sans effet."""
    match name:
        case "sdt":
            supported = parent not in ("ins", "del")
        case "tr" | "tc":
            supported = parent != "sdtContent"
        case "hidden":
            supported = parent != "trPr" or attributes.get("val") in OFF
        case "trackRevisions" | "updateFields":
            supported = attributes.get("val") in OFF
        case "documentProtection":
            supported = attributes.get("edit") != "trackedChanges" and attributes.get("enforcement", "0") in OFF
        case _:
            supported = False
    if not supported:
        raise Unsupported(f"le modèle contient {UNSUPPORTED[name]}")


def check_relations(archive, parts):
    """Refuse un graphique ou une image que le moteur changerait ou perdrait."""
    # Un modèle hostile peut mener des milliers de fois au même fichier : ne le lire qu'une fois.
    for kind, target in sorted({(kind, target) for name in parts for _, kind, target in relations(parts, name)}):
        match kind:
            case "chartEx":
                raise Unsupported("le modèle contient un graphique d'un genre récent, comme une cascade")
            case "chart":
                check_chart(archive, target)
            case "image":
                check_picture(archive, target)


def check_chart(archive, name):
    # Les bulles deviendraient un nuage de points, par exemple.
    if contains(archive, name, rb"<(\w+:)?(area3D|bubble|ofPie|surface3D)Chart\b"):
        raise Unsupported("le modèle contient un graphique que le moteur change en un autre, comme des bulles")
    if contains(archive, name, rb"<(\w+:)?datalabelsRange\b"):
        raise Unsupported("le modèle contient un graphique aux étiquettes prises dans des cellules")
    # Euro-Office peut ajouter au graphique un classeur vide, et Word n'ouvre alors plus le DOCX produit.
    if not contains(archive, name, rb"<(\w+:)?externalData\b"):
        raise Unsupported("le modèle contient un graphique sans classeur")


def check_picture(archive, name):
    try:
        with archive.open(name) as picture:
            start = picture.read(64)
    except KeyError:
        # Les moteurs distinguent les majuscules dans ce nom, ce que Word ne fait pas.
        reason = "une image introuvable sous le nom que donne son lien, majuscules comprises"
        raise Unsupported(f"le modèle contient {reason}") from None
    # Un TIFF peut contenir un SVG dans ses commentaires.
    is_svg = XML_START.match(start) and contains(archive, name, rb"<(\w+:)?svg\b")
    if not KEPT_PICTURES.match(start) and not is_svg:
        kept = "ni PNG, JPEG, GIF, SVG, WMF ou EMF, ni BMP ordinaire"
        raise Unsupported(f"le modèle contient une image que le moteur peut perdre : {kept}")


def contains(archive, name, pattern):
    """Dit si une partie contient ce motif. En UTF-16, elle a un octet nul par lettre."""
    return re.search(pattern, archive.read(name).replace(b"\0", b""))


def relations(parts, name):
    """Donne (identifiant, type, cible) pour chaque relation d'une partie à une autre.

    Le type est réduit à sa fin, comme « header » : son début change dans un DOCX « strict ».
    """
    folder, file = os.path.split(name)
    for _, relation in parts.get(os.path.join(folder, "_rels", file + ".rels"), [])[1:]:
        kind = relation["Type"].rpartition("/")[2]
        # Une image liée à un fichier n'est pas dans l'archive. `elements` a vu si le document en a une copie.
        if kind != "image" or relation.get("TargetMode") != "External":
            yield relation["Id"], kind, full_name(folder, relation["Target"])


def targets(parts, name):
    """Renvoie les parties auxquelles une partie est reliée, par identifiant et par type de relation."""
    found = {}
    for identifier, kind, target in relations(parts, name):
        found[identifier] = found[kind] = target
    return found


def full_name(*path):
    """Renvoie le nom d'une partie dans l'archive, sans barre au début, ni « . », ni « .. »."""
    return os.path.normpath(os.path.join("/", *path)).lstrip("/")
