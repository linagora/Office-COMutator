"""Exemple complet de l'API du proxy : un DOCX et un PDF par patient, comme client/generate.py, mais sans COM.

Usage : python3 docs/example.py MODELE.docx PATIENTS.csv DOSSIER_DE_SORTIE
Le service doit être démarré, et son jeton se trouver dans l'environnement : voir docs/api.md.
"""

import contextlib
import csv
import http.client
import json
import os
import secrets
import sys
import time
from pathlib import Path

PORT = int(os.environ.get("COMUTATOR_PORT", "9673"))
TOKEN = os.environ["COMUTATOR_TOKEN"]
# Plus long que COMUTATOR_MAX_OPERATION_SECONDS : le proxy a le temps de répondre qu'une opération a trop duré.
TIMEOUT_SECONDS = 70

WD_DO_NOT_SAVE_CHANGES = 0
WD_EXPORT_FORMAT_PDF = 17
WD_FORMAT_XML_DOCUMENT = 12
WD_REPLACE_ALL = 2


class ProxyError(Exception):
    """Une erreur rendue par le proxy. `code` est celui que l'application cliente doit recevoir."""

    def __init__(self, error):
        self.id, self.message, self.code = error["id"], error["message"], int(error["code"], 16)
        super().__init__(f"{self.id} : {self.message}")


class Session:
    """Une session, qui tient lieu d'un Word ouvert."""

    def __init__(self):
        # Cet identifiant donne accès aux documents de la session : il doit être impossible à deviner.
        self.path = f"/v1/sessions/{secrets.token_hex(16)}"
        self.number = 0
        send("PUT", self.path, {"application": "word"})

    def perform(self, operation, content):
        """Exécute une opération de la session et renvoie la réponse."""
        self.number += 1
        return send("POST", f"{self.path}/{operation}", content, {"Operation-Number": str(self.number)})


def send(method, path, content, headers={}):
    """Envoie une demande et renvoie la réponse. Après une coupure, renvoie la même demande pendant 30 secondes."""
    deadline = None
    while True:
        try:
            return exchange(method, path, content, headers)
        except (OSError, http.client.HTTPException):
            deadline = deadline or time.monotonic() + 30
            if time.monotonic() > deadline:
                raise
            time.sleep(1)


def exchange(method, path, content, headers):
    """Fait un seul essai. Un document part et revient tel quel, tout le reste en JSON."""
    body = content if isinstance(content, bytes) else json.dumps(content)
    with contextlib.closing(http.client.HTTPConnection("127.0.0.1", PORT, timeout=TIMEOUT_SECONDS)) as connection:
        connection.request(method, path, body, {**headers, "Authorization": f"Bearer {TOKEN}"})
        response = connection.getresponse()
        answer = response.read()
    if response.getheader("Content-Type") == "application/json":
        answer = json.loads(answer)
    if response.status != 200:
        raise ProxyError(answer["error"])
    return answer


def main(template, patients, output_dir):
    template, output_dir = Path(template).read_bytes(), Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    with open(patients, encoding="utf-8", newline="") as file:
        rows = list(csv.DictReader(file))

    session = Session()
    try:
        for row in rows:
            document_path = f"documents/{session.perform('documents', template)['document']}"
            for field, value in row.items():
                find = {
                    "FindText": "{{%s}}" % field,
                    "MatchCase": True,
                    "ReplaceWith": value,
                    "Replace": WD_REPLACE_ALL,
                }
                session.perform(f"{document_path}/replace", find)
            output = output_dir / f"{row['nom']}_{row['prenom']}.docx"
            as_docx = {"method": "SaveAs2", "FileFormat": WD_FORMAT_XML_DOCUMENT}
            output.write_bytes(session.perform(f"{document_path}/save", as_docx))
            as_pdf = {"method": "ExportAsFixedFormat", "ExportFormat": WD_EXPORT_FORMAT_PDF}
            output.with_suffix(".pdf").write_bytes(session.perform(f"{document_path}/save", as_pdf))
            session.perform(f"{document_path}/close", {"SaveChanges": WD_DO_NOT_SAVE_CHANGES})
    finally:
        session.perform("quit", {"SaveChanges": WD_DO_NOT_SAVE_CHANGES})


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
