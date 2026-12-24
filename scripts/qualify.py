"""Phase 4, côté Mac : lance les essais dans la VM, mesure chacun et contrôle les documents produits (macOS).

Usage : PYTHONPATH=tests python3 scripts/qualify.py DOSSIER onlyoffice|euro-office|word SÉRIES NOM_DE_LA_VM
Se lance avec scripts/phase4.sh, qui démarre le service. Écrit DOSSIER/releve.md, sans nom de document ni texte.
"""

import contextlib
import json
import os
import re
import statistics
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import check_documents
import compare_errors
import compare_to_word
from client_calls import calls_at_once, open_at_first_quit, read_calls, working_seconds
from phase1 import WORD_SERIES

# Pour chaque étape, le nom de l'appel qui la fait. `Dispatch` est celui de pywin32 pour créer l'objet `Application`.
STEPS = {
    "Création": "Dispatch",
    "Ouverture": "Open",
    "Remplacement": "Execute",
    "DOCX": "SaveAs2",
    "PDF": "ExportAsFixedFormat",
}
ENGINE, PROXY, LOAD = "Moteur (Mio)", "Proxy (Mio)", "Charge du Mac"
# La durée du travail d'une application, une fois son objet obtenu, et cette durée divisée par celle d'une seule.
WORK, SLOWDOWN = "Travail", "Ralentissement"
MEBIBYTES = {"B": 2**-20, "KiB": 2**-10, "MiB": 1, "GiB": 2**10}


class Report:
    """Le relevé : ses lignes, les défauts de chaque document et les raisons d'un échec."""

    def __init__(self, title):
        self.lines, self.defects, self.failures = [f"# {title}", ""], {}, []

    def write(self, *lines):
        self.lines += [*lines, ""]

    def add_documents(self, folder, defects):
        """Retient les défauts des documents d'un dossier, et dit combien n'en ont pas."""
        self.defects |= {f"{folder}/{name}": found for name, found in defects.items()}
        return conforming(defects)

    def finish(self):
        """Donne le relevé entier. Les défauts, qui citent des documents, ne s'affichent qu'à l'écran."""
        for name, found in self.defects.items():
            for defect in found:
                print(f"{name} : {defect}", file=sys.stderr)
        if any(self.defects.values()):
            self.failures.append("un document au moins n'est pas conforme")
        self.write(f"{conforming(self.defects)} fichiers conformes en tout.")
        for failure in self.failures:
            self.write(f"ÉCHEC : {failure}.")
        return "\n".join(self.lines)


class Service:
    """Le service que scripts/phase4.sh a démarré, et les problèmes relevés après chaque essai."""

    def __init__(self, output):
        self.journal, self.problems = output / "journal.jsonl", []

    def measure(self, trial):
        """Donne la mémoire prise par chaque conteneur après un essai, et note ce qui reste ouvert."""
        figures = {}
        with self.noting(f"{trial} : service impossible à mesurer"):
            self.problems += [f"{trial} : {problem}" for problem in find_leftovers()]
            figures = read_memory()
        return figures

    def stop(self):
        with self.noting("service impossible à arrêter"):
            compose("stop")

    def restore(self):
        """Rétablit le service, et garde le journal du proxy, qui disparaît avec son ancien conteneur."""
        with self.noting("service impossible à rétablir"):
            self.journal.write_text(compose("logs", "--no-log-prefix", "proxy"), encoding="utf-8")
            # Dans un journal neuf, les sessions que l'arrêt a perdues ne passeront pas pour oubliées.
            compose("up", "--detach", "--wait", "--force-recreate", timeout=240)

    @contextlib.contextmanager
    def noting(self, problem):
        """Note une panne au lieu de s'interrompre : elle ne doit pas empêcher d'écrire le relevé."""
        try:
            yield
        except Exception as error:
            self.problems.append(f"{problem} ({type(error).__name__})")


def main(output, program, count, vm):
    service = Service(output) if program != "word" else None
    report = Report(f"Qualification avec {program}")
    report.write(f"{conditions()} Les durées sont en secondes, pour trois patients.")
    if not run_in_vm(output, program, count, vm, service):
        report.failures.append("un essai au moins, ou la lecture par Word, a échoué dans la VM")
    alone = report_series(report, output, count, has_service=bool(service))
    if service:
        report_together(report, output / "ensemble", "Cinq applications à la fois", alone)
        report_together(report, output / "une-tuee", "Les mêmes, à côté d'une sixième qui est tuée", alone)
        report_killed(report, output / "une-tuee" / check_documents.KILLED.stem)
        report_errors(report, output)
        report.failures += service.problems
    text = report.finish()
    (output / "releve.md").write_text(text, encoding="utf-8")
    print(text)
    if service:
        compare_to_word.draw_side_by_side(output.parent, WORD_SERIES)
    if report.failures:
        sys.exit(1)


def run_in_vm(output, program, count, vm, service):
    """Lance les essais dans la VM, et fait ce qu'elle demande au Mac. Dit si tous ont réussi."""
    command = ["scripts/run-in-vm.sh", vm, "phase4.py", str(output), program, str(count)]
    with subprocess.Popen(command, stdout=subprocess.PIPE, encoding="utf-8", errors="replace") as remote:
        for line in remote.stdout:
            match line.split():
                case ["MESURER", trial]:
                    figures = {LOAD: os.getloadavg()[0]} | (service.measure(trial) if service else {})
                    text = json.dumps(figures, ensure_ascii=False)
                    (output / trial / "mesures.json").write_text(text, encoding="utf-8")
                case ["ARRETER"]:
                    service.stop()
                case ["RETABLIR", trial]:
                    service.restore()
                    (output / trial / "retabli").touch()
                case _:
                    print(line.rstrip(), flush=True)
    return remote.returncode == 0


def find_leftovers():
    """Dit ce que le service garde ouvert alors qu'aucune application cliente ne travaille plus."""
    sessions = {"create": set(), "quit": set(), "expire": set()}
    for entry in map(json.loads, compose("logs", "--no-log-prefix", "proxy").splitlines()):
        if entry.get("operation") in sessions and entry["result"] == "ok":
            sessions[entry["operation"]].add(entry["session"])
    if not sessions["create"]:
        # Sans quoi un journal devenu illisible passerait pour un service qui a tout fermé.
        yield "aucune session dans le journal du proxy"
    if still_open := sessions["create"] - sessions["quit"] - sessions["expire"]:
        yield f"sessions encore ouvertes : {len(still_open)}"
    # Le moteur y garde un dossier par document ouvert.
    if folders := compose("exec", "-T", "engine", "ls", "/tmp").split():
        yield f"documents encore ouverts dans le moteur : {len(folders)}"


def read_memory():
    """Donne la mémoire prise par chaque conteneur du service."""
    figures = {}
    for line in compose("stats", "--no-stream", "--format", "json").splitlines():
        container = json.loads(line)
        amount, unit = re.match(r"([\d.]+)([A-Za-z]+)", container["MemUsage"]).groups()
        figures[ENGINE if "-engine-" in container["Name"] else PROXY] = float(amount) * MEBIBYTES[unit]
    return figures


def compose(*arguments, timeout=90):
    """Lance docker compose, et donne ce qu'il affiche."""
    command = ["docker", "compose", "--progress", "quiet", *arguments]
    # Une mesure en lance trois, et phase4.py ne l'attend que 300 s.
    return subprocess.run(command, stdout=subprocess.PIPE, encoding="utf-8", check=True, timeout=timeout).stdout


def report_series(report, output, count, has_service):
    """Contrôle les documents des séries faites l'une après l'autre, et renvoie la durée médiane de leur travail."""
    compared = compare_to_word.compare(output, WORD_SERIES, with_docx=has_service)
    rows = {}
    for number in range(1, count + 1):
        folder = output / f"serie-{number}"
        defects = check_documents.check(folder, with_pdf=True)
        for name in defects:
            defects[name] += compared.get(f"{folder.name}/{name}", ([], None))[0]
        rows[number] = report.add_documents(folder.name, defects), read_durations(folder) | read_measures(folder)
    report.write(f"## {count} séries de suite")
    columns = ["Total", *STEPS, *([ENGINE, PROXY] if has_service else []), LOAD]
    medians = " | ".join(show(median(column, rows)) for column in columns)
    report.write(*table("Série", columns, rows), f"| Médiane | | {medians} |")
    for suffix, pdfs in {".pdf": "PDF produits", ".docx": "PDF que Word tire des DOCX"}.items():
        gaps = [gap for name, (_, gap) in compared.items() if name.endswith(suffix) and gap is not None]
        if gaps:
            gap = show(max(gaps))
            report.write(f"Dans {len(gaps)} {pdfs}, un mot est au plus à {gap} pt de sa place dans la référence.")
    return median(WORK, rows)


def report_together(report, folder, title, alone):
    """Contrôle les applications clientes qui ont travaillé à la fois, et compare leur durée à celle d'une seule."""
    applications = [folder / patients.stem for patients in (*check_documents.FOUR, check_documents.SHORT)]
    rows = {}
    for application in applications:
        defects = check_documents.check_application(application, with_pdf=True)
        figures = read_durations(application)
        if alone and figures:
            figures[SLOWDOWN] = figures[WORK] / alone
        rows[application.name] = report.add_documents(f"{folder.name}/{application.name}", defects), figures
    # Avec un seul patient, sa durée ne se compare pas à celle des autres.
    short, _ = rows.pop(check_documents.SHORT.stem)
    report.write(f"## {title}")
    report.write(*table("Application", [WORK, SLOWDOWN, *STEPS], rows))
    report.write(f"Fichiers conformes de la cinquième, qui n'a qu'un patient : {short}.")
    calls = [read_calls(application) for application in applications]
    at_once, still_open = calls_at_once(calls), open_at_first_quit(calls)
    report.write(f"Appels en cours au même moment, au plus : {at_once}.")
    if at_once < len(rows):
        report.failures.append(f"{folder.name} : les applications n'ont pas travaillé toutes en même temps")
    report.write(f"Documents ouverts quand la première application a quitté : {still_open}.")
    if not still_open:
        report.failures.append(f"{folder.name} : aucune application n'a quitté à côté d'un document ouvert")
    measures = read_measures(folder)
    shown = " ; ".join(f"{column} {show(measures.get(column))}" for column in (ENGINE, PROXY, LOAD))
    report.write(f"Après l'essai : {shown}.")


def report_killed(report, folder):
    """Contrôle ce qu'a laissé une application cliente tuée en plein travail : des fichiers justes, mais pas tous."""
    trial = folder.parent.name
    defects = check_documents.check_application(folder, with_pdf=True)
    left = {name: found for name, found in defects.items() if (folder / name).exists()}
    documents = report.add_documents(f"{trial}/{folder.name}", left)
    report.write(f"L'application tuée a laissé {len(left)} fichiers sur {len(defects)}. Conformes : {documents}.")
    if not 0 < len(left) < len(defects):
        report.failures.append(f"{trial} : la sixième application n'a pas été tuée en plein travail")


def report_errors(report, output):
    """Compare à celles de Word les réponses aux erreurs rejouées, et contrôle les documents produits malgré elles."""
    files = sorted(output.glob("*/reponses.jsonl"))
    answers = [json.loads(line) for file in files for line in file.read_text(encoding="utf-8").splitlines()]
    report.write("## Erreurs")
    report.write(*compare_errors.table(answers))
    report.failures += compare_errors.find_problems(answers)
    for folder, title in {
        "fautes/SaveAs2": "malgré ces fautes, avec `SaveAs2` pour le PDF",
        "fautes/ExportAsFixedFormat": "malgré ces fautes, avec `ExportAsFixedFormat` pour le PDF",
        "relance": "d'une application relancée aussitôt après avoir été tuée",
        "arret": "d'une application lancée après le retour du service",
    }.items():
        documents = report.add_documents(folder, check_documents.check(output / folder, with_pdf=True))
        report.write(f"Fichiers conformes {title} : {documents}.")


def conforming(defects):
    return f"{sum(not found for found in defects.values())}/{len(defects)}"


def read_measures(folder):
    file = folder / "mesures.json"
    return json.loads(file.read_text(encoding="utf-8")) if file.exists() else {}


def read_durations(folder):
    """Donne la durée de chaque étape d'une application cliente. Rien, si elle n'a fait aucun appel."""
    if not (calls := read_calls(folder)):
        return {}
    durations = {"Total": calls[-1].end - calls[0].start, WORK: working_seconds(calls)}
    for step, member in STEPS.items():
        durations[step] = sum(call.end - call.start for call in calls if call.member == member)
    return durations


def table(label, columns, rows):
    """Met des essais en tableau. Chaque ligne donne le nombre de fichiers conformes d'un essai, et ses mesures."""
    yield f"| {label} | Fichiers conformes | {' | '.join(columns)} |"
    yield "|---" * (len(columns) + 2) + "|"
    for name, (documents, figures) in rows.items():
        yield f"| {name} | {documents} | {' | '.join(show(figures.get(column)) for column in columns)} |"


def median(column, rows):
    values = [figures[column] for _, figures in rows.values() if column in figures]
    return statistics.median(values) if values else None


def show(figure):
    if figure is None:
        return "?"
    return f"{figure:.{2 if figure < 10 else 0}f}".replace(".", ",")


def conditions():
    """Dit quand, avec quelle version et sur quelle machine l'essai est fait."""
    version = ["git", "describe", "--always", "--abbrev=7", "--exclude=*", "--dirty= modifié"]
    commit, machine = (
        subprocess.run(command, stdout=subprocess.PIPE, encoding="utf-8", check=True).stdout.split("\n")
        for command in (version, ["sysctl", "-n", "machdep.cpu.brand_string", "hw.ncpu"])
    )
    return f"Le {datetime.now():%d/%m/%Y à %H:%M}, commit {commit[0]}, sur un {machine[0]} de {machine[1]} cœurs."


if __name__ == "__main__":
    if len(sys.argv) != 5:
        sys.exit(__doc__)
    main(Path(sys.argv[1]), sys.argv[2], int(sys.argv[3]), sys.argv[4])
