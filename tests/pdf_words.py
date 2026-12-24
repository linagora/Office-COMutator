"""Lit dans un PDF les mots et leur place, avec les seuls outils de macOS."""

import json
import subprocess
from pathlib import Path
from typing import NamedTuple

SCRIPT = Path(__file__).with_suffix(".js")


class PlacedWord(NamedTuple):
    """Un mot et les bords de son encre, en points, depuis le coin en haut à gauche de sa page."""

    text: str
    page: int
    left: float
    right: float
    top: float
    bottom: float


class Pdf(NamedTuple):
    """Ce que contient un PDF : la largeur et la hauteur de chaque page, en points, et tous les mots."""

    page_sizes: list
    words: list


def read_pdfs(paths):
    """Donne ce que contient chaque PDF, ou None s'il est illisible.

    Un seul lancement pour tous : l'outil de macOS est parfois long à s'arrêter.
    """
    paths = list(paths)
    command = ["osascript", "-l", "JavaScript", SCRIPT, *paths]
    answers = json.loads(subprocess.run(command, capture_output=True, check=True).stdout)
    return {
        path: answer and Pdf(answer[0], [PlacedWord(*word) for word in answer[1]])
        for path, answer in zip(paths, answers)
    }
