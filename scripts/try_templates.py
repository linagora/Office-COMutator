"""Passe chaque modèle d'un dossier dans le service, et dit ce qu'il en rend et ce qu'il refuse.

Se lance avec scripts/try-templates.sh, qui démarre le service.
"""

import io
import os
import re
import sys
from collections import Counter
from pathlib import Path

from docx_text import W, paragraph_text, parse
from example import (
    WD_DO_NOT_SAVE_CHANGES,
    WD_EXPORT_FORMAT_PDF,
    WD_FORMAT_XML_DOCUMENT,
    WD_REPLACE_ALL,
    ProxyError,
    Session,
)

# Méthode de `Documents` qui sert d'habitude à ouvrir ces modèles, selon leur extension.
METHODS = {".docx": "Open", ".docm": "Open", ".dotx": "Add", ".dotm": "Add"}
EXTENSIONS = {".doc", ".dot", ".rtf", *METHODS}
# Premiers octets d'un modèle dans l'ancien format de Word. `zipfile` prendrait les siens pour un DOCX : Word y range un
# fichier ZIP, qui décrit le thème.
OLD_FORMAT = b"\xd0\xcf\x11\xe0"
# Word et macOS laissent de tels fichiers à côté des modèles.
LEFTOVERS = ("~$", "._")
# Formes courantes d'un repère : {{nom}}, [nom], <nom>, #nom#, XXX, ____, .... et …… ; «nom» aussi, mais une citation a
# une espace après son guillemet.
PLACEHOLDER = re.compile(
    r"\{+[^{}\n]+\}+|\[+[^][\n]+\]+|<+[^<>\n]+>+|«[^\s«»][^«»\n]*»|([#$%&@§|~*])\w[\w.-]*\1"
    r"|[Xx]{3,}|_{3,}|\.{4,}|…{2,}"
)
WORD = re.compile(r"[^\W\d_]+")
VALUE = "Essai"

FORMATS = (
    {"method": "SaveAs2", "FileFormat": WD_FORMAT_XML_DOCUMENT},
    {"method": "ExportAsFixedFormat", "ExportFormat": WD_EXPORT_FORMAT_PDF},
)
# Selon le nombre de documents enregistrés.
RESULTS = {2: "DOCX et PDF", 1: "DOCX seulement", 0: "aucun document"}


def paragraphs(element):
    """Paragraphes d'un élément, sans ceux des zones de texte, où Word ne cherche pas."""
    for child in element:
        if child.tag == W + "p":
            yield child
        else:
            yield from paragraphs(child)


def read_body(template):
    """Texte du corps, coupé à chaque paragraphe et à chaque tabulation : aucun repère ne les traverse."""
    document = next(root for root in parse(io.BytesIO(template)).values() if root.tag == W + "document")
    return re.sub("[\t\v]", "\n", "\n".join(map(paragraph_text, paragraphs(document))))


def texts_to_replace(body):
    """Tous les repères, les plus longs d'abord car ils peuvent en contenir d'autres. À défaut, le mot le plus long."""
    if placeholders := {match[0] for match in PLACEHOLDER.finditer(body)}:
        return sorted(placeholders, key=lambda text: (-len(text), text))
    return sorted(WORD.findall(body), key=len, reverse=True)[:1]


def read_cause(error):
    """Cause d'une erreur. Le proxy met la même phrase devant chaque demande qui n'a jamais été comparée à Word."""
    message = error.message.removesuffix(".")
    return message.partition(" : ")[2] if error.id == "not-compared" else message


def open_document(session, extension, template):
    """Ouvre un modèle et renvoie le chemin du document. Un DOTX ou un `.doc` sert à en créer un nouveau.

    Le service reconnaît l'ancien format au contenu du fichier : comme l'adaptateur COM, ne pas l'annoncer.
    """
    arguments = f"method={METHODS[extension]}&extension={extension[1:]}" if extension in METHODS else "method=Add"
    return f"documents/{session.perform(f'documents?{arguments}', template)['document']}"


def replace(session, document, text):
    """Remplace un texte partout dans le corps. Renvoie la cause si le service ne le fait pas."""
    find = {"FindText": text, "MatchCase": True, "ReplaceWith": VALUE, "Replace": WD_REPLACE_ALL}
    try:
        found = session.perform(f"{document}/replace", find)["found"]
    except ProxyError as error:
        # Après toute autre erreur, le proxy a fermé le document.
        if error.id != "not-compared":
            raise
        cause = read_cause(error)
        # D'un argument jamais comparé, le proxy ne donne que le nom.
        if cause == "FindText":
            return "le texte dépasse 255 caractères, ou contient un signe jamais comparé à Word"
        return cause
    return None if found else "le moteur ne trouve pas ce texte"


def shorten(text):
    return text if len(text) <= 45 else f"{text[:44]}…"


def try_template(path):
    """Renvoie le nombre de documents enregistrés, la cause s'il en manque, et {texte essayé: cause s'il est refusé}.

    À la place de ces textes, `None` dit que le modèle n'a pas été ouvert.
    """
    saved, cause, texts = 0, None, None
    try:
        template = path.read_bytes()
    except OSError as error:
        return saved, f"fichier illisible, {error.strerror}", texts
    session = Session()
    try:
        document = open_document(session, path.suffix.lower(), template)
        texts = {}
        if template.startswith(OLD_FORMAT):
            # Le corps d'un modèle de l'ancien format se lit dans le DOCX que le service en fait.
            template = session.perform(f"{document}/save", FORMATS[0])
        # Le service vient d'accepter ce modèle : son XML est lisible, ni trop gros, ni trop imbriqué.
        for text in texts_to_replace(read_body(template)):
            try:
                texts[text] = replace(session, document, text)
            except ProxyError as error:
                texts[text] = read_cause(error)
                raise
        for arguments in FORMATS:
            session.perform(f"{document}/save", arguments)
            saved += 1
    except ProxyError as error:
        cause = read_cause(error)
    finally:
        session.perform("quit", {"SaveChanges": WD_DO_NOT_SAVE_CHANGES})
    return saved, cause, texts


def describe(texts):
    """Dit combien de textes ont été remplacés, si le modèle a été ouvert."""
    if texts is None:
        return ""
    if not texts:
        return " (aucun texte à remplacer)"
    return f" (textes remplacés : {list(texts.values()).count(None)} sur {len(texts)})"


def main(folder):
    # Un nom de fichier mal encodé n'arrête pas la commande.
    sys.stdout.reconfigure(errors="backslashreplace")
    unreadable = []
    walk = os.walk(folder, onerror=unreadable.append)
    files = sorted(Path(place, name) for place, _, names in walk for name in names)
    templates = [path for path in files if path.suffix.lower() in EXTENSIONS and not path.name.startswith(LEFTOVERS)]

    results, causes, replaced, tried = Counter(), Counter(), 0, 0
    for path in templates:
        saved, cause, texts = try_template(path)
        line = f"{RESULTS[saved]:14}  {path.relative_to(folder)}{describe(texts)}"
        texts = texts or {}
        refused = {text: reason for text, reason in texts.items() if reason}
        # Une panne pendant un remplacement est la cause des deux.
        reasons = [cause] if cause and cause not in refused.values() else []
        reasons += [f"« {shorten(text)} », {reason}" for text, reason in refused.items()]
        print(line + (f" : {' ; '.join(reasons)}" if reasons else ""), flush=True)
        results[saved] += 1
        causes.update({cause, *refused.values()} - {None})
        replaced += len(texts) - len(refused)
        tried += len(texts)

    print("\nModèles :")
    for saved, result in RESULTS.items():
        print(f"{results[saved]:4}  {result}")
    print("\nModèles par cause de refus :")
    for cause, count in sorted(causes.items(), key=lambda item: (-item[1], item[0])):
        print(f"{count:4}  {cause}")
    print(f"\nTextes remplacés : {replaced} sur {tried}")
    print(f"Autres fichiers, ignorés : {len(files) - len(templates)}")
    for error in unreadable:
        print(f"Dossier illisible, ignoré : {Path(error.filename).relative_to(folder)}")


if __name__ == "__main__":
    main(sys.argv[1])
