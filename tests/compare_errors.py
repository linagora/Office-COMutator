"""Compare à celles de Word les réponses aux erreurs que replay_errors.py a rejouées.

Chaque réponse porte le nom de la question que word_answers.py a posée à Word.
"""

import json
from collections import defaultdict
from pathlib import Path

WORD_ANSWERS = Path(__file__).with_name("word_answers.jsonl")
NOT_FOUND = "Find.Execute, FindText : 'abc'"
# Word ne dépend d'aucun service : la réponse à cette question et son délai sont ceux que docs/api.md annonce.
NO_SERVICE = "demande de l'objet Application, service arrêté"
UNREACHABLE = "0x800706BA"
# 30 secondes d'essais, et le temps de lancer l'adaptateur COM : 9 secondes relevées sur un poste chargé.
SHORTEST_WAIT, LONGEST_WAIT = 30, 60


def find_problems(answers):
    """Dit quelles réponses ne sont pas celles de Word, ou n'ont pas pris le temps annoncé."""
    known = read_known_answers()
    for answer in answers:
        question, given = answer["case"], show(answer)
        if given != known[question]:
            yield f"{question} : {given} au lieu de {known[question]}"
        elif question == NO_SERVICE and not SHORTEST_WAIT <= answer["seconds"] < LONGEST_WAIT:
            yield f"{question} : réponse au bout de {show_seconds(answer)} s"


def table(answers):
    """Met en tableau chaque question, avec la réponse de Word et celles de l'adaptateur COM."""
    known, replayed = read_known_answers(), defaultdict(list)
    for answer in answers:
        replayed[answer["case"]].append(answer)
    yield "| Question | Word | Adaptateur COM | Fois | Au plus (s) |"
    yield "|---|---|---|---|---|"
    for question, ours in replayed.items():
        given = " ou ".join(dict.fromkeys(map(show, ours)))
        longest = max(ours, key=lambda answer: answer["seconds"])
        yield f"| {question} | {known[question]} | {given} | {len(ours)} | {show_seconds(longest)} |"


def read_known_answers():
    """Donne la réponse de Word à chaque question, et « ? » s'il ne l'a jamais reçue."""
    lines = map(json.loads, WORD_ANSWERS.read_text(encoding="utf-8").splitlines())
    answers = {line["case"]: line for line in lines}
    # À cette question, `result` donne l'état du Find. C'est `seen` qui dit d'abord si Word a trouvé le texte.
    answers[NOT_FOUND] = {"result": answers[NOT_FOUND]["seen"][0]}
    known = {question: show(answer) for question, answer in answers.items()}
    return defaultdict(lambda: "?", known | {NO_SERVICE: UNREACHABLE})


def show(answer):
    """Donne le résultat d'un appel, ou ses codes d'erreur."""
    if "result" in answer:
        return str(answer["result"])
    return answer.get("python") or ", ".join(filter(None, (answer["hresult"], answer["scode"])))


def show_seconds(answer):
    return f"{answer['seconds']:.2f}".replace(".", ",")
