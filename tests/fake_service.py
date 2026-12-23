"""Le vrai proxy devant un faux moteur, pour essayer l'adaptateur COM là où les conteneurs ne peuvent pas tourner.

Usage : python fake_service.py, avec les réglages du proxy dans l'environnement. La première ligne écrite est le port,
les suivantes sont le journal du proxy.
"""

import logging
import sys
import threading
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "proxy"))
import proxy  # noqa: E402


def call_engine(method, path, deadline, content=b""):
    """Remplace l'appel au moteur : réussit toujours, sans rien faire."""
    return b""


if __name__ == "__main__":
    logging.basicConfig(stream=sys.stdout, format="%(message)s", level=logging.INFO)
    proxy.call_engine = call_engine
    threading.Thread(target=proxy.watch_sessions, daemon=True).start()
    server = proxy.Server(("127.0.0.1", 0), proxy.Handler)
    print(server.server_port, flush=True)
    server.serve_forever()
