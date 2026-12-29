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

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "proxy"))
import proxy  # noqa: E402

# Termine chaque document rendu : tous les octets possibles doivent arriver tels quels dans le fichier.
EVERY_BYTE = bytes(range(256))
PRINTED = Path(__file__).resolve().parent.parent / "fixtures" / "pdf" / "onlyoffice.pdf"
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


def call_engine(method, path, deadline, content=b""):
    """Remplace l'appel au moteur : note chaque ordre sans l'exécuter.

    Tous les repères sont trouvés, sauf {{absent}}. Avec la sélection, ils le sont deux fois, puis plus du tout avant
    un retour au début. Le repère {{panne}} arrête le moteur, et {{erreur}} provoque dans le proxy une erreur imprévue.
    Les pages à imprimer sont celles du fichier imprimé.pdf rangé dans le modèle, ou de PRINTED s'il n'y en a pas.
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
        # Windows doit pouvoir les dessiner. Un `.doc` n'est pas une archive.
        with contextlib.suppress(zipfile.BadZipFile, KeyError):
            return zipfile.ZipFile(io.BytesIO(templates[document])).read("imprimé.pdf")
        return PRINTED.read_bytes()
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
