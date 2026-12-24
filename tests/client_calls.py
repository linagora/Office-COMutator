"""Lit la durée des appels COM d'une application cliente, notés par trace_com.py."""

import json
from typing import NamedTuple


class Call(NamedTuple):
    """Un appel COM. Son début et sa fin sont en secondes, sur une horloge commune à tous les programmes du poste."""

    member: str
    start: float
    end: float


def read_calls(folder):
    """Donne les appels d'une application cliente, dans l'ordre. Aucun, si elle n'en a pas laissé."""
    file = folder / "durees.jsonl"
    lines = file.read_text(encoding="utf-8").splitlines() if file.exists() else []
    return [Call(call["member"], call["start"], call["start"] + call["seconds"]) for call in map(json.loads, lines)]
