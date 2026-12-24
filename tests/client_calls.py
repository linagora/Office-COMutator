"""Lit la durée des appels COM des applications clientes, notés par trace_com.py, et dit lesquels ont coïncidé."""

import json
import math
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


def without_creation(application):
    """Donne les appels qu'une application cliente fait une fois son objet `Application` obtenu."""
    return [call for call in application if call.member != "Dispatch"]


def working_seconds(application):
    """Donne la durée de ces appels, du début du premier à la fin du dernier."""
    calls = without_creation(application)
    return calls[-1].end - calls[0].start if calls else 0


def calls_at_once(applications):
    """Compte le plus d'appels en cours au même moment, parmi ceux que ces applications font sur un document."""
    # Lancées ensemble, elles demandent l'objet `Application` ensemble, même si elles travaillent ensuite tour à tour.
    calls = [call for application in applications for call in without_creation(application)]
    return max((sum(other.start <= call.start < other.end for other in calls) for call in calls), default=0)


def open_at_first_quit(applications):
    """Compte les documents ouverts, ou en train de s'ouvrir, quand la première de ces applications a quitté."""
    calls = [call for application in applications for call in application]
    first_quit = min((call.start for call in calls if call.member == "Quit"), default=-math.inf)
    before = [call.member for call in calls if call.start < first_quit]
    return before.count("Open") - before.count("Close")
