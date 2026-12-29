"""Pose à Word et à l'adaptateur COM des questions sur l'impression.

Usage : python printing_answers.py NOM_DU_PROGRAMME DOSSIER_DES_MODELES
L'imprimante par défaut de Windows doit écrire dans un fichier : sinon, des pages sortiraient sur papier.
Écrit une ligne JSON par question, comme word_answers.py. printing_answers.jsonl garde les réponses de Word, avec le nom
et le nombre de pages de chaque travail qu'il a mis dans la file d'attente.
"""

import re
import sys
import threading
from pathlib import Path

import win32api
import win32print
from damaged_docx import damaged
from installed_adapter import refuse_if_named_word, wait_until
from probe_objects import cancel_windows
from probe_word import OMITTED
from word_answers import WORD, Program, ask_for_numbers, set_and_read

PRINT = (
    *("Background", "Append", "Range", "OutputFileName", "From", "To", "Item", "Copies", "Pages", "PageType"),
    *("PrintToFile", "Collate", "ActivePrinterMacGX", "ManualDuplexPrint", "PrintZoomColumn", "PrintZoomRow"),
    *("PrintZoomPaperWidth", "PrintZoomPaperHeight"),
)
# L'appel de la bibliothèque Word d'AutoIt, puis celui d'un programme qui donne tout.
AUTOIT = dict(zip(PRINT, (False, False, 0, "", "", "", 0, 1, "", 0, 0, True), strict=False))
EVERY_ARGUMENT = dict(zip(PRINT, (*AUTOIT.values(), "", False, 0, 0, 0, 0), strict=True))
# L'appel qu'écrit l'enregistreur de macros. Application.PrintOut a un argument de plus, le treizième : un fichier.
PRINT_ACTIVE = (*PRINT[:12], "FileName", *PRINT[12:])
MACRO = {
    **{"FileName": "", "Range": 0, "Item": 7, "Copies": 1, "Pages": "", "PageType": 0, "Collate": True},
    **{"Background": True, "PrintToFile": False, "PrintZoomColumn": 0, "PrintZoomRow": 0},
    **{"PrintZoomPaperWidth": 0, "PrintZoomPaperHeight": 0},
}

# Ce qu'on écrit dans ActivePrinter. `{name}` est l'imprimante par défaut de Windows, `{port}` son port, et `{alias}`
# celui que Windows lui donne dans la session, comme « Ne01: ».
PRINTERS = (
    # Word ne vérifie pas le port.
    *("{name}", "{name} on {port}", "{name} on {alias}", "{name} on Ne99:", "{lower}"),
    # Il refuse ces choix, et garde le dernier qu'il a accepté.
    *("Inconnue", "{name} on", " {name} ", "{name},winspool,{alias}", "{name} sur {alias}", "{name} auf {alias}", 3),
    *("{name} ON {alias}", "{name}  on {alias}"),
)

# Les sections de chaque document, avec leur nombre de pages et le numéro de la première, puis ce qu'on y demande.
# Ne jamais essayer Copies="" dans Word : il imprimerait sans fin.
DOCUMENTS = {
    "Contrat d'essai.docx": (
        [(5, 1)],
        [
            *({}, {"Background": False}, {"Background": True}, {"Range": 0}, {"Range": 2}, {"Range": 1}),
            *({"Range": 3, "From": "2", "To": "3"}, {"Range": 3, "From": 2, "To": 3}, {"Range": 3, "From": "2"}),
            *({"Range": 3, "To": "2"}, {"Range": 3, "From": "4", "To": "2"}, {"Range": 3, "From": "4", "To": "9"}),
            *({"Range": 3, "From": "8", "To": "9"}, {"Range": 3}, {"From": "2", "To": "3"}),
            *({"Range": 3, "From": "", "To": ""}, {"Range": 3, "From": "0", "To": "2"}),
            *({"Range": 4, "Pages": pages} for pages in ("2", "2,4-5", "2, 4-5", "2;4-5", "4,2", "2,2", "5-4", "4-9")),
            *({"Range": 4, "Pages": pages} for pages in ("9", "", "abc")),
            *({"Range": 4}, {"Range": 4, "Pages": 3}, {"Range": 4, "Pages": "-2"}, {"Range": 4, "Pages": "4-"}),
            *({"Pages": "2"}, {"Range": 0, "Pages": "2"}, {"PageType": 1}, {"PageType": 2}),
            {"Range": 4, "Pages": "2-5", "PageType": 1},
            *({"Range": 4, "Pages": pages} for pages in ("2,9", "9-4", "1-3,2-4", "5-4,1,1", "02", " 2", "2 - 3")),
            *({"Range": 4, "Pages": pages} for pages in ("0-2", "2-", "2,", ",2", "-", "２")),
            *({"Range": 3, "From": "0"}, {"Range": 3, "From": "2", "To": ""}, {"Range": 3, "From": "", "To": "2"}),
            *({"Range": 4, "Pages": pages, "PageType": 1} for pages in ("5-2", "5,4,3", "3,3", "2")),
            *({"Range": 3, "From": "2", "To": "5", "PageType": 2}, {"PageType": 1, "Copies": 2, "Collate": True}),
            *({"PageType": -1}, {"PageType": "1"}, {"Range": -1}, {"Range": "4", "Pages": "2"}, {"Append": True}),
            *({"From": 2, "To": 3}, {"Pages": 3}, {"Background": "abc"}),
        ],
    ),
    "Commence à 5.docx": (
        [(5, 5)],
        [
            *({"Range": 3, "From": "6", "To": "7"}, {"Range": 3, "From": "1", "To": "2"}),
            *({"Range": 4, "Pages": "6-7"}, {"Range": 4, "Pages": "2"}),
        ],
    ),
    "Trois sections.docx": (
        [(2, 1), (2, 1), (2, 1)],
        [
            *({"Range": 3, "From": "2", "To": "2"}, {"Range": 3, "From": "1", "To": "3"}),
            *({"Range": 4, "Pages": pages} for pages in ("2", "4", "p2s2", "s2", "p2s1-p1s3")),
            {"Range": 3, "From": "p1s2", "To": "p2s2"},
            # Omis, Collate garde la dernière valeur donnée à Word.
            *({"Copies": 2}, {"Copies": 2, "Collate": True}, {"Copies": 2, "Collate": False}, {"Copies": "2"}),
            *({"Copies": copies} for copies in (0, -1, 2.6, "abc", None, True)),
            *({"Range": 9}, {"Range": "abc"}, {"Range": 4, "Pages": "2", "Copies": 2}, {"PageType": 3}),
            *({"Item": 7}, {"Item": 0}, {"Item": 9}, AUTOIT, EVERY_ARGUMENT),
            *({"Copies": copies, "Collate": True} for copies in ("0", "32768", 32768, "-1", "2,5", "deux")),
            *({"Copies": copies, "Collate": True} for copies in ("0000002", " 2", 1.5)),
        ],
    ),
}


def print_only(target, names=PRINT, /, **arguments):
    """Appelle `PrintOut` d'un document, ou de Word avec `PRINT_ACTIVE`. Les arguments absents sont omis."""
    values = [arguments.get(name, OMITTED) for name in names]
    while values and values[-1] is OMITTED:
        values.pop()
    # pywin32 oublierait tout argument nommé qui en suit un omis.
    target.PrintOut(*values)


def numbered(template, sections):
    """Remplace le corps d'un modèle par des pages. Chaque section a leur nombre, et le numéro de la première."""
    body = ""
    for pages, first in sections:
        settings = f'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:start="{first}"/></w:sectPr>'
        next_section = f"<w:p><w:pPr>{settings}</w:pPr></w:p>"
        text = "<w:p><w:r><w:t>Une feuille</w:t></w:r>{}</w:p>"
        body += text.format('<w:r><w:br w:type="page"/></w:r>') * (pages - 1) + text.format("") + next_section
    # La dernière section est décrite par le corps lui-même, et non par un paragraphe.
    body = body.removesuffix(next_section) + settings
    changed = f"<w:body>{body}</w:body>".encode()
    return damaged(template, "word/document.xml", lambda part: re.sub(rb"(?s)<w:body>.*</w:body>", changed, part))


class Queue:
    """La file d'attente de l'imprimante par défaut de Windows, qui doit écrire dans un fichier de ce poste."""

    def __init__(self, program):
        # Sans le « W », pywin32 lit une ancienne valeur du registre, qui n'est pas toujours la bonne.
        self.program, self.name = program, win32print.GetDefaultPrinterW()
        self.printer = win32print.OpenPrinter(self.name)
        port = win32print.GetPrinter(self.printer, 2)["pPortName"]
        if not re.match(r"[A-Za-z]:\\", port):
            raise RuntimeError("L'imprimante par défaut n'écrit pas dans un fichier : ses pages sortiraient.")
        _, alias = win32api.GetProfileVal("devices", self.name, "").split(",")
        self.names = {"name": self.name, "lower": self.name.lower(), "port": port, "alias": alias}

    def choose(self, text):
        """Écrit dans ActivePrinter, puis le relit."""
        self.program.application.ActivePrinter = text.format(**self.names) if isinstance(text, str) else text
        return self.read()

    def read(self):
        """Lit ActivePrinter, et remplace par `{name}` ou `{lower}` le nom de l'imprimante de ce poste."""
        given = self.program.application.ActivePrinter
        return next((f"{{{key}}}" for key, name in self.names.items() if name == given), given)

    def check(self):
        """Avant chaque impression : Word a sa propre imprimante, qui n'est pas toujours celle de Windows."""
        if self.program.is_word:
            self.program.application.ActivePrinter = self.name
            if self.program.application.ActivePrinter != self.name:
                raise RuntimeError("Word n'a pas pris l'imprimante par défaut de Windows.")

    def jobs(self):
        return win32print.EnumJobs(self.printer, 0, 100, 1)

    def is_ready(self):
        """Dit si Word a remis toutes ses pages."""
        spooling = any(job["Status"] & win32print.JOB_STATUS_SPOOLING for job in self.jobs())
        return not spooling and self.program.application.BackgroundPrintingStatus == 0

    def empty(self):
        """Attend que Word ait tout remis, relève ses travaux et leur nombre de pages, puis les supprime."""
        wait_until(self.is_ready, 60)
        seen = [[job["pDocument"], job["TotalPages"]] for job in self.jobs()]
        for job in self.jobs():
            win32print.SetJob(self.printer, job["JobId"], 0, None, win32print.JOB_CONTROL_DELETE)
        wait_until(lambda: not self.jobs())
        return seen


def main(name, fixtures):
    if name == WORD:
        refuse_if_named_word()
    folder = Path(fixtures).resolve()
    template = (folder / "template.docx").read_bytes()
    threading.Thread(target=cancel_windows, args=([],), daemon=True).start()
    program = Program(name)
    word, queue = program.application, Queue(program)

    def ask(case, *target, **arguments):
        queue.check()
        program.ask(case, lambda: print_only(*target, **arguments), queue.empty)

    def ask_with(case, arguments, *target):
        given = ", ".join(f"{argument}={value!r}" for argument, value in arguments.items())
        ask(f"{case}, {given or 'sans argument'}", *target, **arguments)

    try:
        members = "ActivePrinter", "BackgroundPrintingStatus", "Options", "PrintOut"
        ask_for_numbers(program, "Application", word, members)
        ask_for_numbers(program, "Options", word.Options, ("PrintBackground",))
        program.ask("BackgroundPrintingStatus sans document", lambda: word.BackgroundPrintingStatus)
        program.ask("BackgroundPrintingStatus = 0", lambda: set_and_read(word, "BackgroundPrintingStatus", 0))
        program.ask("Options.PrintBackground", lambda: word.Options.PrintBackground)
        for value in (False, True):
            case = f"Options.PrintBackground = {value}"
            program.ask(case, lambda value=value: set_and_read(word.Options, "PrintBackground", value))
        program.ask("ActivePrinter au départ", queue.read)
        for text in PRINTERS:
            program.ask(f"ActivePrinter = {text!r}", lambda text=text: queue.choose(text))
        program.ask("ActivePrinter après ces refus", queue.read)
        program.ask("ActivePrinter = ''", lambda: queue.choose(""))
        for file, (sections, questions) in DOCUMENTS.items():
            (folder / file).write_bytes(numbered(template, sections))
            document = program.open(str(folder / file), False, True)
            for arguments in questions:
                ask_with(file, arguments, document)
            program.close_all()
        ask("Application.PrintOut sans document", word)
        document = program.open(str(folder / "Contrat d'essai.docx"), False, True)
        ask_for_numbers(program, "Document", document, ("Application",))
        ask("macro enregistrée", word, PRINT_ACTIVE, **MACRO)
        for arguments in ({"Range": 4, "Pages": "2,4-5"}, {"PageType": 1}, {"Range": 4, "Pages": ""}, {"Copies": 0}):
            ask_with("Application.PrintOut", arguments, word, PRINT_ACTIVE)
        program.close_all()
        hidden = program.open(str(folder / file), *[OMITTED] * 10, False)
        ask("document ouvert avec Visible=False", hidden)
        ask("de même, par Application.PrintOut", word)
        hidden.Activate()
        ask("puis après Activate", hidden)
        ask("document créé avec Visible=False", program.add(str(folder / "template.docx"), OMITTED, OMITTED, False))
        ask("nouveau document", program.add(str(folder / "template.docx")))
    finally:
        program.quit()


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
