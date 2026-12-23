"""Le vrai proxy devant un faux moteur, pour essayer l'adaptateur COM là où les conteneurs ne peuvent pas tourner.

Usage : python fake_service.py, avec les réglages du proxy dans l'environnement. La première ligne écrite est le port,
les suivantes sont le journal du proxy. Un document rendu contient, en JSON, les ordres que le moteur a reçus pour lui.
"""

import hashlib
import json
import logging
import sys
import threading
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "proxy"))
import proxy  # noqa: E402

# Termine chaque document rendu : tous les octets possibles doivent arriver tels quels dans le fichier.
EVERY_BYTE = bytes(range(256))
documents = {}


def call_engine(method, path, deadline, content=b""):
    """Remplace l'appel au moteur : note chaque ordre sans l'exécuter. Seul le repère {{absent}} n'est pas trouvé."""
    if method != "POST":
        return b""
    _, document, action = path.split("/")
    match action:
        case "open":
            documents[document] = [["open", hashlib.sha256(content).hexdigest()]]
            return b""
        case "close":
            del documents[document]
            return b""
        case "check-printing":
            return b"[]"
    order = json.loads(content)
    documents[document].append([action, order])
    if action == "save":
        return json.dumps(documents[document]).encode() + EVERY_BYTE
    return b"0" if "".join(order["find"]) == "{{absent}}" else b"1"


if __name__ == "__main__":
    logging.basicConfig(stream=sys.stdout, format="%(message)s", level=logging.INFO)
    proxy.call_engine = call_engine
    threading.Thread(target=proxy.watch_sessions, daemon=True).start()
    server = proxy.Server(("127.0.0.1", 0), proxy.Handler)
    print(server.server_port, flush=True)
    server.serve_forever()
