"""Le vrai proxy devant un faux moteur, pour essayer l'adaptateur COM là où les conteneurs ne peuvent pas tourner.

Usage : python fake_service.py, avec les réglages du proxy dans l'environnement. La première ligne écrite est le port,
les suivantes sont le journal du proxy. Un document rendu contient, en JSON, les ordres que le moteur a reçus pour lui.
"""

import contextlib
import hashlib
import io
import json
import logging
import re
import sys
import threading
import urllib.parse
import zipfile
from pathlib import Path

from pdf_objects import A4, blank_pages

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "proxy"))
import proxy  # noqa: E402

# Termine chaque document rendu : tous les octets possibles doivent arriver tels quels dans le fichier.
EVERY_BYTE = bytes(range(256))
documents, templates = {}, {}


def check_kind(template, method="Open", extension=None):
    """Refuse les mêmes sortes de modèles que l'adaptateur moteur, dont les contrôles ne tournent pas sous Windows.

    Dit, comme lui, si l'original est dans l'ancien format de Word.
    """
    if template.startswith(b"\xd0\xcf\x11\xe0"):
        if extension:
            raise proxy.Refusal("old-format")
        return True
    try:
        with zipfile.ZipFile(io.BytesIO(template)) as archive:
            types = archive.read("[Content_Types].xml")
    except zipfile.BadZipFile:
        raise proxy.Refusal("corrupted-template") from None
    body, macros = re.search(rb"(document|template)(\.macroEnabled\w*)?\.main\+xml", types).groups()
    kind = ("doc" if body == b"document" else "dot") + ("m" if macros else "x")
    if extension not in (kind, None):
        raise proxy.Refusal("wrong-extension")
    if macros or (kind, method, extension) == ("dotx", "Open", None):
        raise proxy.Refusal("not-compared", "macros, ou DOTX sans son extension")
    return False


def read_part(template, name):
    """Renvoie une partie d'un modèle, vide s'il ne l'a pas ou si c'est un `.doc`."""
    with contextlib.suppress(zipfile.BadZipFile, KeyError), zipfile.ZipFile(io.BytesIO(template)) as archive:
        return archive.read(name)
    return b""


def read_pages(template):
    """Renvoie toutes les pages du document, dans un vrai PDF, car Windows doit pouvoir les dessiner.

    C'est le fichier imprimé.pdf rangé dans le modèle. S'il n'y en a pas, elles sont blanches : une, puis une de plus
    par saut de page ou de section.
    """
    breaks = re.findall(rb'<w:br w:type="page"/>|</w:sectPr></w:pPr>', read_part(template, "word/document.xml"))
    return read_part(template, "imprimé.pdf") or blank_pages(*[A4] * (1 + len(breaks)))


def call_engine(method, path, deadline, content=b""):
    """Remplace l'appel au moteur : note chaque ordre sans l'exécuter.

    Tous les repères sont trouvés, sauf {{absent}}. Avec la sélection, ils le sont deux fois, puis plus du tout avant
    un retour au début. Le repère {{panne}} arrête le moteur, et {{erreur}} provoque dans le proxy une erreur imprévue.
    """
    if method != "POST":
        return b""
    path, _, query = path.partition("?")
    _, document, action = path.split("/")
    match action:
        case "open":
            is_old_format = check_kind(content, **dict(urllib.parse.parse_qsl(query)))
            documents[document], templates[document] = [["open", hashlib.sha256(content).hexdigest()]], content
            return json.dumps(is_old_format).encode()
        case "close":
            del documents[document], templates[document]
            return b""
        case "check-printing":
            return b"[]"
        case "check-page-numbers":
            # Le numéro donné à la première page de chaque section.
            numbers = re.findall(rb'<w:pgNumType w:start="(\d+)"', read_part(templates[document], "word/document.xml"))
            if numbers not in ([], [b"1"]):
                raise proxy.Refusal("not-compared", "pages qui ne sont pas numérotées de 1 à n")
            return b""
        case "count-pages":
            return json.dumps(len(re.findall(rb"/Type /Page\b", read_pages(templates[document])))).encode()
        case "compatibility-mode":
            with zipfile.ZipFile(io.BytesIO(templates[document])) as template:
                parts = b"".join(map(template.read, template.namelist()))
            mode = re.search(rb'"compatibilityMode".*?w:val="(\d+)"', parts)
            return json.dumps(mode[1].decode() if mode else "12").encode()
        case "home" | "type":
            documents[document].append([action, json.loads(content or "null")])
            return b""
    order = json.loads(content)
    if action == "save" and order.get("for_printer"):
        return read_pages(templates[document])
    if action == "save":
        # Enregistrer deux fois donne deux fois le même document, comme avec un vrai moteur.
        return json.dumps([*documents[document], [action, order]]).encode() + EVERY_BYTE
    documents[document].append([action, order])
    # Sans `MatchCase`, le proxy donne les deux casses de chaque lettre. La première est celle du texte cherché.
    text = "".join(forms[0] for forms in order["find"])
    if text == "{{panne}}":
        raise proxy.Refusal("engine-failure")
    if text == "{{erreur}}":
        raise RuntimeError
    if action == "find":
        orders = documents[document]
        since = max((number for number, (name, _) in enumerate(orders) if name == "home"), default=0)
        searched = [one["find"] for name, one in orders[since:] if name == "find"]
        return json.dumps(text != "{{absent}}" and searched.count(order["find"]) <= 2).encode()
    return b"0" if text == "{{absent}}" else b"1"


if __name__ == "__main__":
    logging.basicConfig(stream=sys.stdout, format="%(message)s", level=logging.INFO)
    proxy.call_engine = call_engine
    threading.Thread(target=proxy.watch_sessions, daemon=True).start()
    server = proxy.Server(("127.0.0.1", 0), proxy.Handler)
    print(server.server_port, flush=True)
    server.serve_forever()
