"""Cherche dans des scripts les membres de Word que l'adaptateur COM n'a pas, sans les lancer ni appeler Word.

Usage : python3 scripts/find_missing_members.py SCRIPT...

Les fichiers donnés ensemble forment un seul programme, comme un script et la bibliothèque qu'il emploie.
"""

import codecs
import io
import itertools
import re
import sys
import tokenize
from collections import defaultdict
from pathlib import Path
from typing import NamedTuple

INTERFACES_FILE = Path(__file__).resolve().parent.parent / "com-adapter" / "Interfaces.cs"
INTERFACE = re.compile(r"public interface (\w+)\s*\{(.*?)\n\}", re.S)
# Un membre que l'adaptateur COM refuse toujours, marqué `Refused`, manque aussi au script : il n'est pas lu ici.
MEMBER = re.compile(r"\[DispId\((?![^\]]*\bRefused\()[^\]]*\]\s+(\w+) (\w+)\s*[({]")
PROGID = re.compile(r"\W*(?:Poc)?Word\.Application(?:\.\d+)?\W*", re.I)

# Les mots de chaque langage. Après `join`, qui continue la ligne, un point appartient au mot d'avant.
BASIC = r"""
    (?P<skip>'[^\n]*|\bRem\b[^\n]*)
    |(?P<join>[ \t]_[ \t]*\n[ \t]*)
    |(?P<text>"(?:[^"\n]|"")*"|\d[\w.]*)
    |(?P<name>[^\W\d]\w*)
    |(?P<end>\n|:(?!=))
    |(?P<mark>:=|\S)
"""
AUTOIT = r"""
    (?P<skip>;[^\n]*|^[ \t]*\#c(?:s|omments-start)\b.*?^[ \t]*\#c(?:e|omments-end)\b|^[ \t]*\#[^\n]*)
    |(?P<join>[ \t]_[ \t]*(?:;[^\n]*)?\n[ \t]*)
    |(?P<text>"(?:[^"\n]|"")*"|'(?:[^'\n]|'')*'|\d[\w.]*)
    |(?P<name>[$@]?[^\W\d]\w*)
    |(?P<end>\n)
    |(?P<mark>\S)
"""
POWERSHELL = r"""
    (?P<skip><\#.*?\#>|(?<![^\s;(){}])\#[^\n]*|`\n)
    |(?P<text>@'\n.*?\n'@|@"\n.*?\n"@|'(?:[^']|'')*'
        |"(?:[^"`$]|`.|""|\$(?!\()|\$\((?:[^()"]|"[^"]*"|\((?:[^()"]|"[^"]*")*\))*\))*"
        |\b(?:Poc)?Word\.Application\b[\w.]*|\d[\w.]*)
    |(?P<name>\$(?:\w+:)?\w+|(?<=\.)[^\W\d]\w*|[^\W\d][\w-]*)
    |(?P<option>-[^\W\d]\w*)
    |(?P<end>[\n;])
    |(?P<mark>\S)
"""
# Expression dans un texte de PowerShell, comme "Pages : $($document.Name)".
EMBEDDED = re.compile(r"\$\(((?:[^()]|\((?:[^()]|\([^()]*\))*\))*)\)")
# Un script AutoIt nomme ainsi ses bibliothèques, comme Word.au3.
INCLUDE = re.compile(r"""^[ \t]*\#include[ \t]*[<"'](?:[^<>"'\n]*[\\/])?([^<>"'\n\\/]+)""", re.I | re.M)
MACROS = {".bas", ".cls", ".frm"}
LEXERS = {
    **dict.fromkeys([".vbs", *MACROS], re.compile(BASIC, re.I | re.X)),
    ".au3": re.compile(AUTOIT, re.I | re.M | re.S | re.X),
    ".ps1": re.compile(POWERSHELL, re.I | re.S | re.X),
}
PYTHON = {
    tokenize.NAME: "name",
    tokenize.STRING: "text",
    tokenize.NUMBER: "text",
    tokenize.NEWLINE: "end",
    tokenize.OP: "mark",
}

CLOSERS = {")", "]", "}"}
# Ce qui annonce une fonction. Ailleurs, « function » peut être une variable.
DEFINITIONS = {".py": {"def"}, ".ps1": {"function"}, ".au3": {"func"}}
# Ce qui annonce les variables propres à une fonction. En Python, celles qu'elle affecte le sont sans rien annoncer.
DECLARATIONS = {".py": set(), ".ps1": set(), ".au3": {"local", "static"}}
# Mots d'un en-tête de fonction qui ne sont pas des paramètres.
MODIFIERS = {"byval", "byref", "optional", "const", "self", "cls"}
# Fonctions d'ailleurs qui rendent l'objet qu'on leur donne.
PASSING = {"createinstance", "dispatch", "ensuredispatch", "enumerate", "list", "seterror"}
# Membres d'un texte ou d'un nombre dans ces langages, et non de Word. En Python, leur casse les distingue.
OF_VALUES = {
    *dir(str),
    *"Contains EndsWith GetType IndexOf Length Replace Split StartsWith".split(),
    *"Substring ToLower ToString ToUpper Trim TrimEnd TrimStart".split(),
}
# Membres de l'application qu'une macro de Word emploie sans la nommer, selon la bibliothèque de types de Word.
GLOBALS = set(
    """
    activedocument activeprinter activeprotectedviewwindow activewindow addins answerwizard assistant autocaptions
    autocorrect autocorrectemail buildkeycode captionlabels centimeterstopoints changefileopendirectory checkspelling
    cleanstring commandbars creator customdictionaries customizationcontext ddeexecute ddeinitiate ddepoke dderequest
    ddeterminate ddeterminateall dialogs documents fileconverters findkey fontnames getspellingsuggestions
    hangulhanjadictionaries help inchestopoints isobjectvalid issandboxed keybindings keysboundto keystring
    landscapefontnames languages languagesettings linestopoints listgalleries macrocontainer millimeterstopoints
    newwindow normaltemplate options parent picastopoints pixelstopoints pointstocentimeters pointstoinches
    pointstolines pointstomillimeters pointstopicas pointstopixels portraitfontnames printpreview
    protectedviewwindows recentfiles repeat selection showvisualbasiceditor statusbar synonyminfo system tasks
    templates vbe windows wordbasic
    """.split()
)


class Token(NamedTuple):
    kind: str
    text: str
    line: int
    # Collé à un mot ou à une parenthèse fermée. Un point qui ne l'est pas renvoie au bloc `With`.
    glued: bool = True
    # « $script:word » est la variable « $word », que tout le programme voit.
    is_shared: bool = False


class Thing(NamedTuple):
    """Un objet que tient le programme. Sans interface, il vient d'un membre que l'adaptateur COM n'a pas."""

    path: str
    interface: str = ""


class Script(NamedTuple):
    path: Path
    suffix: str
    tokens: list
    # Inclus par un autre script : seules comptent ses fonctions que le programme appelle.
    is_library: bool


APPLICATION = Thing("Application", "_Application")
# Le nom de Word dans un texte. Une fonction d'ailleurs qui le reçoit, comme CreateObject, rend l'objet `Application`.
WORD_NAME = Thing("Word.Application")


def read_interfaces(source):
    """Ce que rend chaque membre de chaque interface. Les noms sont en minuscules : COM ne regarde pas la casse."""
    return {
        name: {member.lower(): kind for kind, member in MEMBER.findall(body)}
        for name, body in INTERFACE.findall(source)
    }


def read_text(path):
    """Lit un script en UTF-16, en UTF-8 ou, comme une macro exportée, dans l'ancien codage de Windows."""
    try:
        content = path.read_bytes()
    except OSError as error:
        sys.exit(f"{path} : fichier illisible, {error.strerror}")
    if content.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        text = content.decode("utf-16")
    else:
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("cp1252", "replace")
    return text.replace("\r\n", "\n").replace("\r", "\n")


def read_tokens(lexer, text, line=1):
    end, can_be_followed = 0, False
    for match in lexer.finditer(text):
        kind, word = match.lastgroup, match[0]
        if kind == "skip":
            continue
        if kind != "join":
            at = line + text.count("\n", 0, match.start())
            is_glued = can_be_followed and match.start() == end
            is_shared = word.lower().startswith(("$script:", "$global:"))
            yield Token(kind, re.sub(r"^\$\w+:", "$", word), at, is_glued, is_shared)
            can_be_followed = kind in ("name", "text") or word in CLOSERS
        end = match.end()
        if lexer is LEXERS[".ps1"] and word.startswith(('"', '@"')):
            for embedded in EMBEDDED.finditer(word):
                start = at + word.count("\n", 0, embedded.start())
                yield Token("mark", "(", start)
                yield from read_tokens(lexer, embedded[1], start)
                yield Token("mark", ")", start)


def read_python(text):
    """Les mots d'un script Python, où `endfunc` termine chaque fonction, comme en AutoIt."""
    columns, is_first = [], True
    for token in tokenize.generate_tokens(io.StringIO(text).readline):
        if token.type not in PYTHON:
            continue
        if is_first:
            while columns and token.start[1] <= columns[-1]:
                columns.pop()
                yield Token("name", "endfunc", token.start[0])
            if re.match(r"\s*(async\s+)?def\b", token.line):
                columns.append(token.start[1])
        yield Token("end" if token.string == ";" else PYTHON[token.type], token.string, token.start[0])
        is_first = token.type == tokenize.NEWLINE


class Reader:
    """Lit un programme en suivant les objets de Word d'une variable à l'autre."""

    def __init__(self, interfaces, scripts):
        self.interfaces = interfaces
        self.scripts = scripts
        # Ce que tient chaque variable, sous (fonction, nom), et ce que rend chaque fonction, sous ("", nom).
        # L'attribut d'une classe du programme, comme `self.word`, est sous ("", ".word").
        self.things = defaultdict(set)
        # Les paramètres de chaque fonction, sous la même forme et dans leur ordre.
        self.parameters = {}
        # Ceux de toutes les fonctions.
        self.all_parameters = set()
        # Les variables que tout le programme voit, parce qu'il les nomme hors d'une fonction.
        self.shared = set()
        # Dit de chaque (fonction, nom) s'il est propre à la fonction : il cache alors celui que tout le programme voit.
        self.own = {}
        # Les fonctions appelées, et tous les mots lus : une bibliothèque a aussi des fonctions que rien ne nomme.
        self.called, self.words = set(), set()
        # Un membre manquant écrit de deux façons, comme `Saved` et `saved`, ne compte qu'une fois.
        self.spellings = {}
        texts = [token.text.lower() for script in scripts for token in script.tokens]
        creates_word = any(map(PROGID.fullmatch, texts)) or "new word . application" in " ".join(texts)
        # Une macro qui crée Word tourne ailleurs, comme dans Excel, qui a aussi `Application` et `Selection`.
        self.is_in_word = not creates_word and all(script.suffix in MACROS for script in scripts)

    def read(self):
        """Relit le programme tant qu'il apprend ce que tient une variable, puis donne les membres de chaque script."""
        # La première lecture ne sert qu'à connaître les fonctions et les variables nommées plus loin.
        for script in self.scripts:
            self.read_script(script)
        for things in self.things.values():
            things.clear()
        known = -1
        while known != (known := len(self.words) + sum(map(len, self.things.values()))):
            found = [(script.path, *self.read_script(script)) for script in self.scripts]
        return found

    def read_script(self, script):
        self.is_python, self.is_shell = script.suffix == ".py", script.suffix == ".ps1"
        self.is_basic = script.suffix == ".vbs" or script.suffix in MACROS
        self.definitions = DEFINITIONS.get(script.suffix, {"sub", "function"})
        self.declarations = DECLARATIONS.get(script.suffix, {"dim", "static"})
        self.is_library = script.is_library
        self.tokens, self.at = [*script.tokens, Token("end", "\n", 0)], 0
        self.blocks, self.class_name = [], ""
        # La fonction en cours, celle à qui sont ses variables, et les fonctions qui la contiennent.
        self.function, self.scope, self.outer = "", "", []
        # Ce que le début d'une commande donne à la suite, ou None hors de « | », et ce que tient `$_`.
        self.piped, self.current = None, set()
        self.missing, self.supported = defaultdict(set), set()
        while self.peek():
            self.expression()
            # Une parenthèse en trop.
            self.at += 1
        return self.missing, self.supported

    def peek(self, offset=0):
        return self.tokens[self.at + offset] if self.at + offset < len(self.tokens) else None

    def sees(self, *texts):
        return self.peek() is not None and self.peek().text.lower() in texts

    def take(self):
        self.at += 1
        return self.tokens[self.at - 1]

    def expression(self, *ends, is_statement=False):
        """Lit jusqu'à l'un de ces signes ou à la fin d'une parenthèse, et renvoie les objets trouvés."""
        things, last, piped = set(), set(), None
        while (token := self.peek()) and token.text not in CLOSERS.union(ends):
            if token.kind == "end" and is_statement:
                break
            if token.kind == "end":
                self.at += 1
                things, last, piped = things | last, set(), None
            elif token.text == "|":
                self.at += 1
                # La suite d'une commande peut être à la ligne.
                while self.peek() and self.peek().kind == "end":
                    self.at += 1
                last, piped = set(), self.elements(last) or piped or set()
            elif self.is_python and token.text == "as":
                self.at += 1
                self.assign_to(self.take().text.lower(), last)
            else:
                self.piped = piped
                last |= self.term()
        return things | last

    def statement(self, *ends):
        return self.expression(*ends, is_statement=True)

    def group(self):
        """Lit la fin d'une parenthèse ou d'un bloc."""
        outer, self.current = self.current, self.current if self.piped is None else self.piped
        things = self.expression()
        self.at, self.current = self.at + 1, outer
        return things

    def term(self):
        """Lit le terme suivant et renvoie les objets qu'il donne."""
        token, following = self.take(), self.peek()
        name = token.text.lower()
        # Une fonction peut aussi être nommée dans un texte, comme dans Call("Remplir").
        self.words.add(name.strip("\"'"))
        if token.kind == "text":
            return {WORD_NAME} if PROGID.fullmatch(name) else set()
        if name in ("(", "[", "{"):
            return self.chain(self.group())
        if name == "." and self.blocks and following.kind == "name":
            return self.chain(self.blocks[-1], member=self.take())
        if token.kind != "name":
            return set()
        if token.is_shared or not self.scope:
            self.shared.add(name)
        if name == "endfunc" or name == "end" and self.is_basic and self.sees("sub", "function", "property"):
            self.at += name == "end"
            if self.outer:
                self.function, self.scope = self.outer.pop()
        elif name in self.definitions and following.kind == "name":
            self.definition()
        elif name == "property" and self.sees("get", "let", "set"):
            self.at += 1
            self.definition()
        elif name == "class":
            self.class_name = following.text.lower()
        elif name == "param" and self.sees("("):
            self.parameters[self.function] = self.read_parameters()
        elif name == "global":
            words = itertools.takewhile(lambda token: token.kind == "name" or token.text == ",", self.tokens[self.at :])
            names = [token.text.lower() for token in words]
            self.shared.update(names)
            self.own.update(dict.fromkeys(((self.scope, name) for name in names), False))
        elif name in self.declarations and self.scope and following.kind == "name":
            self.declaration()
        elif name == "catch" and self.is_shell:
            while self.peek() and not self.sees("{"):
                self.at += 1
            # `$_` y tient l'erreur.
            self.at, self.piped = self.at + 1, set()
            return self.group()
        elif name in ("with", "endwith") and not self.is_python:
            # `End With` ferme le bloc.
            if following.kind != "end":
                self.blocks.append(self.statement())
            elif self.blocks:
                self.blocks.pop()
        elif name in ("for", "foreach"):
            self.loop()
        elif name in ("return", "yield"):
            things = self.statement()
            self.give(("", self.function), things)
            return things
        elif name == "new-object":
            return {APPLICATION} if WORD_NAME in self.statement() else set()
        elif name in ("as", "new") and self.is_basic:
            return self.type()
        elif self.sees("as") and self.is_basic:
            self.at += 1
            self.give(self.key(name), self.type())
        elif self.sees("="):
            self.assign()
        elif name in ("$_", "$psitem"):
            return self.chain(self.current)
        elif name in self.parameters and self.is_shell:
            return self.command(name)
        elif name in self.parameters and self.is_basic and not self.sees("(", ".") and following.kind != "end":
            return self.call(name, self.arguments(is_statement=True))
        elif self.is_in_word and self.key(name) not in self.things:
            return self.macro_term(token)
        else:
            return self.chain(self.held(name), name)
        return set()

    def key(self, name):
        """Sous quelle clé est rangé ce que tient un nom : celle de sa fonction, ou celle de tout le programme."""
        key = (self.scope, name)
        is_shared = name in self.shared or name in self.parameters or name.startswith(".")
        return ("", name) if is_shared and not self.own.get(key) else key

    def held(self, name):
        """Ce que tient un nom. Le paramètre d'une fonction jamais appelée ici tient ce que tient ailleurs ce nom."""
        key = self.key(name)
        if key not in self.all_parameters or key[0] in self.called:
            return self.things.get(key, set())
        return set().union(*(things for (_, other), things in self.things.items() if other == name))

    def macro_term(self, token):
        """Lit un nom dans une macro de Word, qui emploie les membres de son application sans la nommer."""
        name = token.text.lower()
        if name == "application" or name == "word" and self.sees("."):
            if self.sees(".") and self.peek(1).text.lower() == "application":
                self.at += 2
            return self.chain({APPLICATION})
        return self.chain({APPLICATION}, member=token) if name in GLOBALS else self.chain(set(), name)

    def declaration(self):
        """Lit des variables propres à la fonction, comme « Dim a, b(2) », avec leur type ou leur valeur."""
        while True:
            while self.sees("const", "static"):
                self.at += 1
            key = (self.scope, self.peek().text.lower())
            self.own[key] = True
            # Dans une macro de Word, ce nom n'est plus celui d'un membre de l'application.
            self.give(key, set())
            self.statement(",")
            if not self.sees(","):
                break
            self.at += 1

    def assign_to(self, name, things):
        """Donne des objets à la variable qu'une instruction affecte."""
        # Pas en PowerShell : dans « $word.Quit(); $word = $null », la fonction lit d'abord celle du programme.
        if self.is_python and self.scope and not name.startswith("."):
            self.own.setdefault((self.scope, name), True)
        self.give(self.key(name), things)

    def assign(self):
        """Donne la valeur lue après « = » au nom qui précède. Python et PowerShell en acceptent plusieurs."""
        at, targets = self.at + 1, []
        while True:
            at -= 2
            targets.append("." * (self.tokens[at - 1].text == ".") + self.tokens[at].text.lower())
            while self.tokens[at - 1].text == ".":
                at -= 2
            # En Python, un type peut aussi suivre le nom : « word: Any = … ».
            if self.tokens[at - 1].text not in (",", ":") or self.tokens[at - 2].kind != "name":
                break
        if not (self.is_python or self.is_shell) or at and self.tokens[at - 1].kind != "end":
            del targets[1:]
        self.at += 1
        values = [self.statement(",")]
        while len(targets) > 1 and self.sees(","):
            self.at += 1
            values.append(self.statement(","))
        if len(values) != len(targets):
            values = [set().union(*values)] * len(targets)
        for target, things in zip(targets, reversed(values)):
            self.assign_to(target, things)

    def loop(self):
        """Donne aux variables d'une boucle les éléments parcourus. Ne lit rien d'une boucle sur des nombres."""
        words = []
        while (token := self.peek(len(words))).kind == "name" or token.text in ("(", ")", ","):
            words.append(token.text.lower())
            if words[-1] == "in":
                self.at += len(words)
                things = self.elements(self.statement(":"))
                # En PowerShell, une parenthèse entoure toute la boucle : « foreach ($x in $y) ».
                self.at += words.count("(") > words.count(")")
                for name in words:
                    self.assign_to(name, things)
                break

    def type(self):
        """Objet d'un type de VBA, comme « Word.Document » ou, dans une macro de Word, « Document »."""
        if self.sees("new"):
            self.at += 1
        is_of_word = self.sees("word") and self.peek(1).text == "."
        if is_of_word:
            self.at += 2
        if not (is_of_word or self.is_in_word) or self.peek().kind != "name":
            return set()
        name = self.take().text
        for interface in self.interfaces:
            if interface.strip("_").lower() == name.lower():
                return {self.known(interface)}
        return {Thing(name)} if is_of_word else set()

    def definition(self):
        """Lit l'en-tête d'une fonction ou, en PowerShell, toute la fonction."""
        name = self.take().text.lower()
        if name == "__init__":
            # Le programme lance cette méthode en appelant la classe.
            name = self.class_name
        self.outer.append((self.function, self.scope))
        # Une fonction voit les variables de celle qui la contient.
        self.function, self.scope = name, self.scope or name
        parameters = self.read_parameters() if self.sees("(") else []
        # En PowerShell, `param` peut les donner plus loin.
        self.parameters.setdefault(name, parameters)
        if self.is_library and name not in self.words:
            while self.peek() and not self.sees("endfunc"):
                self.at += 1
        if self.sees("as"):
            self.at += 1
            self.give(("", name), self.type())
        if self.is_shell:
            while self.peek(1) and self.peek().kind == "end":
                self.at += 1
            self.at += 1
            # Une fonction de PowerShell rend tout ce que donnent ses commandes.
            self.give(("", name), self.group())
            self.function, self.scope = self.outer.pop()

    def read_parameters(self):
        """Lit des paramètres entre parenthèses, avec leur type et leur valeur par défaut."""
        keys = []
        self.at += 1
        while self.peek() and not self.sees(")"):
            token = self.take()
            if token.text == "[":
                # Type ou attribut de PowerShell.
                self.group()
            elif token.kind == "name" and token.text.lower() not in MODIFIERS:
                keys.append((self.scope, token.text.lower()))
                self.give(keys[-1], self.expression(","))
        self.at += 1
        self.all_parameters.update(keys)
        self.own.update(dict.fromkeys(keys, True))
        return keys

    def arguments(self, is_statement=False):
        """Les objets que donne chaque argument, après son nom s'il en a un."""
        found = []
        while not found or self.sees(","):
            self.at += bool(found)
            name = ""
            if self.peek(1) and self.peek(1).text == ("=" if self.is_python else ":="):
                name = self.take().text.lower()
                self.at += 1
            found.append((name, self.expression(",", is_statement=is_statement)))
        return found

    def command(self, name):
        """Appelle une fonction de PowerShell : une espace sépare ses arguments, et « -nom » peut les précéder."""
        arguments = []
        while self.peek() and self.peek().kind != "end" and not self.sees("|", *CLOSERS):
            option = "$" + self.take().text[1:].lower() if self.peek().kind == "option" else ""
            if not option or self.peek().kind not in ("end", "option"):
                arguments.append((option, self.term()))
        return self.call(name, arguments)

    def call(self, name, arguments):
        """Donne ses arguments à une fonction du programme, et renvoie ce qu'elle rend."""
        self.called.add(name)
        positions = iter(self.parameters[name])
        for argument, things in arguments:
            named = [key for key in self.parameters[name] if argument and key[1].startswith(argument)]
            for key in named or itertools.islice(positions, 1):
                self.give(key, things)
        return self.things[("", name)]

    def give(self, key, things):
        """Ajoute des objets à ceux que tient un nom, sauf ceux tirés d'eux.

        Avec « Set mot = mot.Next », la relecture du programme ne finirait jamais.
        """
        held = tuple(f"{thing.path}." for thing in self.things[key])
        self.things[key] |= {thing for thing in things if not thing.path.startswith(held)}

    def chain(self, things, name="", member=None):
        """Suit les membres appelés l'un après l'autre sur des objets.

        `name` est la variable ou la fonction qui donne ces objets, `member` un membre déjà lu.
        """
        line, is_known = 0, bool(things)
        while True:
            if not member and self.sees(".") and self.peek().glued and self.peek(1).kind == "name":
                self.at += 1
                member = self.take()
            if member and is_known:
                if self.is_of_value(things, member.text):
                    break
                name, things = "", self.follow(things, member.text)
                # Un appel peut occuper plusieurs lignes : garder celle de son premier membre manquant.
                line = line or member.line * any(not thing.interface for thing in things)
            elif member:
                if self.sees("="):
                    self.assign()
                    return set()
                name = member.text.lower()
                name = name if name in self.parameters else f".{name}"
                things = self.things.get(("", name), set())
                is_known = bool(things)
            elif self.sees("(", "["):
                opening = self.take()
                arguments = self.arguments()
                self.at += 1
                if name and name in self.parameters:
                    things = self.call(name, arguments)
                elif is_known:
                    things = self.elements(things)
                else:
                    given, function = set().union(*(things for _, things in arguments)), name.strip(".")
                    things = given if function in PASSING else set()
                    things = {APPLICATION} if WORD_NAME in given else things
                    if WORD_NAME in given and function == "ensuredispatch":
                        # pywin32 y demande une bibliothèque de types inscrite. Celle de l'adaptateur COM ne l'est pas.
                        self.missing["gencache.EnsureDispatch"].add(opening.line)
                name, is_known = "", is_known or bool(things)
            else:
                break
            member = None
        for thing in things:
            if line and not thing.interface:
                self.missing[thing.path].add(line)
        # Un membre qui reste est celui d'un texte : ce qu'il donne n'est pas de Word.
        return things if not member else set()

    def is_of_value(self, things, member):
        """Dit si ce membre est celui d'un texte ou d'un nombre, ou une constante de Word."""
        is_supported = any(member.lower() in self.interfaces.get(thing.interface, ()) for thing in things)
        return not is_supported and (member in OF_VALUES or member.lower().startswith("wd"))

    def follow(self, things, member):
        """Objets que donne un membre de ces objets. Quand l'un d'eux l'a, les autres ne comptent pas."""
        key = member.lower()
        holders = [thing.interface for thing in things if key in self.interfaces.get(thing.interface, ())]
        self.supported.update((interface, key) for interface in holders)
        if holders:
            kinds = {self.interfaces[interface][key] for interface in holders}
            return {self.known(kind) for kind in kinds if kind in self.interfaces}
        # Le membre qui donne un objet inconnu est déjà compté.
        paths = [thing.path for thing in things if thing.interface] or [thing.path for thing in things]
        return {Thing(self.spellings.setdefault(f"{path}.{key}".lower(), f"{path}.{member}")) for path in paths}

    def known(self, interface):
        return Thing(interface.strip("_"), interface)

    def elements(self, things):
        """Ce qu'on trouve dans ces objets par leur numéro ou par une boucle."""
        return {
            self.known(self.interfaces[thing.interface]["item"])
            if "item" in self.interfaces.get(thing.interface, ())
            else thing
            for thing in things
        }


def load_scripts(paths):
    """Les scripts, et le nom des bibliothèques AutoIt qu'ils incluent sans qu'on les ait données."""
    texts = {path: read_text(path) for path in paths}
    included = {name.lower(): name for text in texts.values() for name in INCLUDE.findall(text)}
    scripts = []
    for path, text in texts.items():
        suffix = ".ps1" if path.suffix.lower() == ".psm1" else path.suffix.lower()
        try:
            tokens = [*(read_python(text) if suffix == ".py" else read_tokens(LEXERS[suffix], text))]
        except (SyntaxError, tokenize.TokenError) as error:
            sys.exit(f"{path} n'est pas un script Python correct : {error}")
        scripts.append(Script(path, suffix, tokens, path.name.lower() in included))
    given = {path.name.lower() for path in texts}
    return scripts, sorted(name for key, name in included.items() if key not in given)


def main(paths):
    if sys.version_info < (3, 12):
        # Un Python plus ancien ne sépare pas les mots d'un texte `f"…"` : il y manquerait des membres sans le dire.
        sys.exit("Il faut Python 3.12 ou plus récent.")
    unknown = [path for path in paths if Path(path).suffix.lower() not in (*LEXERS, ".psm1", ".py")]
    if unknown:
        sys.exit(f"Langage inconnu : {', '.join(unknown)}. Extensions acceptées : {' '.join(LEXERS)} .psm1 .py")
    interfaces = read_interfaces(INTERFACES_FILE.read_text(encoding="utf-8"))
    scripts, not_given = load_scripts(map(Path, paths))
    found = Reader(interfaces, scripts).read()
    if not any(missing or supported for _, missing, supported in found):
        sys.exit("Aucun objet de Word trouvé. Donner aussi le fichier qui crée l'objet `Application`.")
    for path, missing, supported in found:
        if not missing and not supported:
            print(f"{path} : aucun membre de Word trouvé")
            continue
        count = f"{len(missing)} membre{'s' * (len(missing) > 1)} manquant{'s' * (len(missing) > 1)}"
        print(f"{path} : {count if missing else 'aucun membre manquant'}, {len(supported)} pris en charge")
        for name, lines in sorted(missing.items(), key=lambda item: (min(item[1]), item[0])):
            print(f"  {name} : ligne{'s' * (len(lines) > 1)} {', '.join(map(str, sorted(lines)))}")
    if not_given:
        print(f"Inclus et non lus : {', '.join(not_given)}. Donner aussi ceux qui emploient Word.")
    return int(any(missing for _, missing, _ in found))


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]) if sys.argv[1:] else __doc__)
