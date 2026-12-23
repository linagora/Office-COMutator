"""Tests de l'adaptateur COM, tel que le voit une application cliente.

Usage, sous Windows, une fois l'adaptateur COM compilé : python -X utf8 tests/test_com.py
Ils ajoutent ses clés de registre pour le compte courant, puis les retirent.
Le proxy est le vrai, devant un faux moteur.
"""

import contextlib
import csv
import json
import os
import secrets
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import winreg
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pythoncom
import win32com.client
import win32gui
import win32process

ROOT = Path(__file__).resolve().parent.parent
ADAPTER = ROOT / "artifacts" / "com-adapter"
NAME = "PocWord.Application"
CLASS = "{1762140F-8029-4FD8-AB7F-DADEFFE8C068}"
FOLDER = Path(os.environ["LOCALAPPDATA"], "Office-COMutator")
SETTINGS = FOLDER / "adapter.env"
JOURNAL = FOLDER / "adapter.log"
PREVIOUS_JOURNAL = FOLDER / "adapter.log.1"
TOKEN = secrets.token_hex(32)

# Les numéros de Word : une application cliente peut les employer sans les demander.
VISIBLE, DISPLAY_ALERTS, QUIT = 23, 94, 1105
METHOD, READ, WRITE = pythoncom.DISPATCH_METHOD, pythoncom.DISPATCH_PROPERTYGET, pythoncom.DISPATCH_PROPERTYPUT

VBSCRIPT = """
Set word = CreateObject("PocWord.Application")
WScript.Echo Abs(word.Visible), word.DisplayAlerts
word.Visible = True
word.DisplayAlerts = -1
WScript.Echo Abs(word.Visible), word.DisplayAlerts
word.Quit 0
On Error Resume Next
word.Quit 0
WScript.Echo Hex(Err.Number)
"""
POWERSHELL = """
$word = New-Object -ComObject PocWord.Application
"$([int]$word.Visible) $($word.DisplayAlerts)"
$word.Visible = $true
$word.DisplayAlerts = -1
"$([int]$word.Visible) $($word.DisplayAlerts)"
$word.Quit([ref]0)
try { $word.Quit([ref]0) } catch { "{0:X}" -f $_.Exception.GetBaseException().HResult }
"""
# .NET est le seul de ces programmes à savoir donner un argument par son nom.
QUIT_BY_NAME = """
$word = New-Object -ComObject PocWord.Application
[void][System.__ComObject].InvokeMember("Quit", "InvokeMethod", $null, $word, @(0), $null, $null, @("savechanges"))
"""


def run(*command):
    done = subprocess.run(list(map(str, command)), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if done.returncode:
        raise RuntimeError(f"{command} : {done.stdout}{done.stderr}")
    return done.stdout.strip().splitlines()


def run_script(system, extension, script):
    """Lance un script avec le programme de Windows qui le lit, en version 64 (System32) ou 32 bits (SysWOW64)."""
    programs = {
        "vbs": ("cscript.exe", "//nologo"),
        "ps1": (r"WindowsPowerShell\v1.0\powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"),
    }
    program, *options = programs[extension]
    with tempfile.TemporaryDirectory() as folder:
        file = Path(folder, f"script.{extension}")
        file.write_text(script, encoding="utf-8")
        return run(Path(os.environ["SystemRoot"], system, program), *options, file)


class Service:
    """Le proxy, dans un autre processus, et les lignes de son journal."""

    def __init__(self):
        limits = {"MAX_SIZE_MB": "50", "MAX_OPERATION_SECONDS": "60", "MAX_SILENCE_SECONDS": "600"}
        settings = {"COMUTATOR_TOKEN": TOKEN} | {f"COMUTATOR_{name}": value for name, value in limits.items()}
        command = [sys.executable, "-X", "utf8", str(ROOT / "tests" / "fake_service.py")]
        self.process = subprocess.Popen(
            command, stdout=subprocess.PIPE, text=True, encoding="utf-8", env=os.environ | settings
        )
        self.port = int(self.process.stdout.readline())
        self.log = []
        threading.Thread(target=self.read_log, daemon=True).start()

    def read_log(self):
        for line in self.process.stdout:
            self.log.append(json.loads(line))

    def sessions(self, operation):
        """Numéros des sessions qui ont réussi une opération."""
        wanted = {"operation": operation, "result": "ok"}
        return [entry["session"] for entry in self.log if wanted.items() <= entry.items()]


def write_settings(**changes):
    """Écrit les réglages de l'adaptateur COM, sauf ceux qui valent None."""
    settings = {"COMUTATOR_URL": f"http://127.0.0.1:{SERVICE.port}", "COMUTATOR_TOKEN": TOKEN} | changes
    lines = ["# Réglages d'essai", "", *(f"{name}={value}" for name, value in settings.items() if value)]
    SETTINGS.write_text("\n".join(lines), encoding="utf-8")


def read_journal():
    """Lignes du journal de l'adaptateur COM."""
    if not JOURNAL.exists():
        return []
    return [json.loads(line) for line in JOURNAL.read_text(encoding="utf-8").splitlines()]


def adapters():
    """Numéros des processus de l'adaptateur COM."""
    rows = csv.reader(run("tasklist", "/fi", "imagename eq PocWord.exe", "/fo", "csv", "/nh"))
    return {int(row[1]) for row in rows if len(row) > 1}


def visible_windows():
    """Numéros des processus qui ont une fenêtre visible."""
    found = set()

    def look(window, _):
        if win32gui.IsWindowVisible(window):
            found.add(win32process.GetWindowThreadProcessId(window)[1])

    win32gui.EnumWindows(look, None)
    return found


def wait_until(condition, seconds=10):
    """Attend une condition, et dit si elle a été remplie à temps."""
    deadline = time.monotonic() + seconds
    while not condition() and time.monotonic() < deadline:
        time.sleep(0.05)
    return condition()


def read_registry(path=r"Software\Classes"):
    """Relève les clés du compte courant où COM cherche ses objets, avec leurs valeurs."""
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
        subkeys, values, _ = winreg.QueryInfoKey(key)
        found = {path: [winreg.EnumValue(key, i) for i in range(values)]}
        names = [winreg.EnumKey(key, i) for i in range(subkeys)]
    for name in names:
        # Windows y note sans cesse des dates, et COM n'y cherche rien.
        if name != "Local Settings":
            found |= read_registry(rf"{path}\{name}")
    return found


def remove_files():
    for file in (SETTINGS, JOURNAL, PREVIOUS_JOURNAL):
        file.unlink(missing_ok=True)


def setUpModule():
    global SERVICE
    installed = [str(file) for file in (SETTINGS, JOURNAL) if file.exists()]
    installed += [key for key in read_registry() if CLASS in key or NAME in key]
    if installed:
        sys.exit(f"L'adaptateur COM est déjà installé pour ce compte. À retirer avant les tests : {installed}")
    SERVICE = Service()
    unittest.addModuleCleanup(SERVICE.process.kill)
    FOLDER.mkdir(exist_ok=True)
    unittest.addModuleCleanup(remove_files)
    write_settings()
    unittest.addModuleCleanup(run, ADAPTER / "unregister.cmd")
    run(ADAPTER / "register.cmd")


class ComTest(unittest.TestCase):
    def setUp(self):
        # Fait en dernier : quel que soit le test, aucun processus ne doit rester.
        self.addCleanup(self.assertAdapterStops)

    def start(self):
        """Demande l'objet Application, qui sera quitté à la fin du test."""
        word = win32com.client.DispatchEx(NAME)
        self.addCleanup(self.quit, word)
        return word

    def start_and_find_session(self):
        """Demande l'objet Application, et trouve le numéro de sa session dans le journal du proxy."""
        before = len(SERVICE.sessions("create"))
        word = self.start()
        self.assertTrue(wait_until(lambda: len(SERVICE.sessions("create")) > before))
        return word, SERVICE.sessions("create")[-1]

    def quit(self, word):
        """Quitte, sauf si c'est déjà fait."""
        with contextlib.suppress(pythoncom.com_error):
            word.Quit(0)

    @contextlib.contextmanager
    def assertFails(self, code, inner_code=None):
        """Vérifie le code que reçoit l'application cliente, et celui que porte l'exception s'il y en a une."""
        with self.assertRaises(pythoncom.com_error) as caught:
            yield caught
        details = caught.exception.excepinfo
        codes = [caught.exception.hresult, *(details[5:6] if details else ())]
        expected = [code, *([inner_code] if inner_code else ())]
        self.assertEqual([f"0x{one & 0xFFFFFFFF:08X}" for one in codes], [f"0x{one:08X}" for one in expected])
        if inner_code:
            self.assertEqual(details[1], "Microsoft Word")

    def assertAdapterStops(self):
        self.assertTrue(wait_until(lambda: not adapters()), "un adaptateur COM reste ouvert")


class RegistrationTest(unittest.TestCase):
    def test_adds_two_keys_and_removes_them(self):
        run(ADAPTER / "unregister.cmd")
        before = read_registry()
        run(ADAPTER / "register.cmd")
        during = read_registry()
        run(ADAPTER / "unregister.cmd")
        after = read_registry()
        run(ADAPTER / "register.cmd")

        self.assertEqual(after, before)
        program = f'"{ADAPTER / "PocWord.exe"}"'
        added = {key: values for key, values in during.items() if key not in before}
        self.assertEqual({key: during[key] for key in before}, before)
        self.assertEqual(
            added,
            {
                rf"Software\Classes\{NAME}": [],
                rf"Software\Classes\{NAME}\CLSID": [("", CLASS, winreg.REG_SZ)],
                rf"Software\Classes\CLSID\{CLASS}": [],
                rf"Software\Classes\CLSID\{CLASS}\LocalServer32": [("", program, winreg.REG_SZ)],
            },
        )


class ClientProgramTest(ComTest):
    """Les mêmes appels, depuis des programmes qui n'emploient pas COM de la même façon."""

    def test_vbscript_and_powershell_start_and_quit(self):
        gone = {"vbs": "1CE", "ps1": "800706BA"}
        scripts = {"vbs": VBSCRIPT, "ps1": POWERSHELL}
        with ThreadPoolExecutor(4) as pool:
            answers = {
                (system, extension): pool.submit(run_script, system, extension, script)
                for system in ("System32", "SysWOW64")
                for extension, script in scripts.items()
            }
        for (system, extension), answer in answers.items():
            with self.subTest(system=system, extension=extension):
                self.assertEqual(answer.result(), ["0 0", "1 -1", gone[extension]])

    def test_names_an_argument(self):
        quitted = len(SERVICE.sessions("quit"))
        self.assertEqual(run_script("System32", "ps1", QUIT_BY_NAME), [])
        self.assertTrue(wait_until(lambda: len(SERVICE.sessions("quit")) == quitted + 1))

    def test_works_without_the_description_of_the_types(self):
        word = win32com.client.dynamic.DumbDispatch(NAME)
        # pywin32 ne sait alors pas appeler Quit, même celui de Word.
        self.addCleanup(word._oleobj_.Invoke, QUIT, 0, METHOD, True, 0)
        word.Visible = True
        self.assertIs(word.Visible, True)
        with self.assertFails(0x80020009, 0x800A16E6):
            word.Quit  # noqa: B018
        self.assertIs(word.Visible, True)


class ApplicationTest(ComTest):
    def test_reads_back_what_it_was_given(self):
        word = self.start()
        self.assertEqual((word.Visible, word.DisplayAlerts), (False, 0))
        for member, given, read in (
            ("Visible", True, True),
            ("Visible", False, False),
            ("Visible", -1, True),
            ("Visible", "0", False),
            ("Visible", 0.4, True),
            ("DisplayAlerts", True, -1),
            ("DisplayAlerts", -2, -2),
            ("DisplayAlerts", "-1", -1),
            ("DisplayAlerts", 0, 0),
        ):
            with self.subTest(member, given=given):
                setattr(word, member, given)
                self.assertIs(type(getattr(word, member)), type(read))
                self.assertEqual(getattr(word, member), read)

    def test_shows_no_window(self):
        self.start().Visible = True
        self.assertEqual(visible_windows() & adapters(), set())

    def test_reading_quit_does_not_quit(self):
        word = self.start()
        with self.assertFails(0x80020009, 0x800A16E6):
            word._oleobj_.Invoke(QUIT, 0, READ, True)
        self.assertIs(word.Visible, False)

    def test_refuses_a_wrong_call_like_word(self):
        word = self.start()._oleobj_
        self.assertEqual(word.GetIDsOfNames(0, "quit", "RouteDocument"), (QUIT, 2))
        for wrong, codes, call in (
            ("membre inconnu", (0x80020006,), lambda: word.GetIDsOfNames(0, "Version")),
            ("argument inconnu", (0x80020006,), lambda: word.GetIDsOfNames(0, "Quit", "Now")),
            ("numéro inconnu", (0x80020003,), lambda: word.Invoke(99999, 0, READ, True)),
            ("argument de trop", (0x8002000E,), lambda: word.Invoke(QUIT, 0, METHOD, True, 0, 0, 0, 0)),
            ("propriété appelée", (0x80020009, 0x800A16E7), lambda: word.Invoke(VISIBLE, 0, METHOD, True)),
            ("jamais comparé", (0x80020009, 0x80004001), lambda: word.Invoke(QUIT, 0, METHOD, True, -1)),
        ):
            with self.subTest(wrong), self.assertFails(*codes):
                call()
        self.assertIs(word.Invoke(VISIBLE, 0, READ, True), False)

    def test_refuses_a_wrong_value_like_word(self):
        word = self.start()._oleobj_
        for member, value, codes in (
            (VISIBLE, "abc", (0x80020005,)),
            (VISIBLE, None, (0x80020005,)),
            (DISPLAY_ALERTS, None, (0x80020005,)),
            (DISPLAY_ALERTS, 2**40, (0x8002000A,)),
            (DISPLAY_ALERTS, 5, (0x80020009, 0x800A16D3)),
            (DISPLAY_ALERTS, 1, (0x80020009, 0x800A16D3)),
            (DISPLAY_ALERTS, -3, (0x80020009, 0x800A16D3)),
            (DISPLAY_ALERTS, 2.4, (0x80020009, 0x800A16D3)),
        ):
            with self.subTest(member=member, value=value):
                with self.assertFails(*codes):
                    word.Invoke(member, 0, WRITE, False, value)
                self.assertEqual(word.Invoke(member, 0, READ, True), 0)

    def test_quit_ends_the_session_and_the_process(self):
        start = len(SERVICE.log)
        word, session = self.start_and_find_session()
        word.Quit(0)
        self.assertTrue(wait_until(lambda: session in SERVICE.sessions("quit")))
        for moment in ("tout de suite", "une fois le processus arrêté"):
            with self.subTest(moment), self.assertFails(0x800706BA):
                word.Visible
            self.assertAdapterStops()
        cut = wait_until(lambda: any("error" in entry for entry in SERVICE.log[start:]), seconds=1)
        self.assertFalse(cut, "le proxy a vu la connexion coupée")

    def test_each_application_has_its_process_and_its_session(self):
        (first, one), (second, other) = self.start_and_find_session(), self.start_and_find_session()
        self.assertNotEqual(one, other)
        self.assertEqual(len(adapters()), 2)
        first.Quit(0)
        self.assertTrue(wait_until(lambda: len(adapters()) == 1))
        self.assertIs(second.Visible, False)
        self.assertNotIn(other, SERVICE.sessions("quit"))

    def test_does_not_start_without_its_service(self):
        """Comme quand Word ne démarre pas. Le journal dit pourquoi."""
        self.addCleanup(write_settings)
        for changes, code, reason in (
            ({"COMUTATOR_TOKEN": "x" * 32}, 0x80070005, "Jeton absent ou faux."),
            ({"COMUTATOR_TOKEN": None}, 0x80070057, "COMUTATOR_TOKEN"),
            ({"COMUTATOR_URL": "localhost:9673"}, 0x80070057, "COMUTATOR_URL"),
            # Le port 9 n'est pas ouvert.
            ({"COMUTATOR_URL": "http://127.0.0.1:9"}, 0x800706BA, "ne répond pas"),
            (None, 0x80070002, "adapter.env"),
        ):
            with self.subTest(changes):
                if changes:
                    write_settings(**changes)
                else:
                    SETTINGS.unlink()
                with self.assertFails(code):
                    win32com.client.DispatchEx(NAME)
                line = read_journal()[-1]
                self.assertEqual((line["member"], line["result"]), ("CreateInstance", f"0x{code:08X}"))
                self.assertIn(reason, line["message"])


class JournalTest(ComTest):
    def test_notes_each_call_and_no_secret(self):
        start = len(read_journal())
        word = self.start()
        word.Visible = True
        with self.assertRaises(AttributeError):
            word.Version  # noqa: B018
        word.Quit(0)
        lines = read_journal()[start:]
        self.assertEqual(
            [(line["object"], line["member"], line["result"], line.get("message")) for line in lines],
            [
                ("Application", "CreateInstance", "ok", None),
                ("Application", "Visible", "ok", "Réglé à True : aucune fenêtre ne s'affiche."),
                ("Application", "Version", "0x80020006", "Membre inconnu."),
                ("Application", "Quit", "ok", None),
            ],
        )
        self.assertEqual(len({line["process"] for line in lines}), 1)
        text = JOURNAL.read_text(encoding="utf-8")
        self.assertNotIn(TOKEN, text)
        # Un identifiant de session compte 32 chiffres hexadécimaux.
        self.assertNotRegex(text, "[0-9A-Fa-f]{32}")

    def test_keeps_the_lines_of_all_adapters(self):
        def read_often(_):
            pythoncom.CoInitialize()
            word = win32com.client.DispatchEx(NAME)
            for _ in range(100):
                word.Visible  # noqa: B018
            word.Quit(0)

        start = len(read_journal())
        with ThreadPoolExecutor(4) as pool:
            list(pool.map(read_often, range(4)))
        self.assertEqual(len(read_journal()) - start, 4 * 102)

    def test_quit_is_noted_even_if_the_journal_is_busy(self):
        word = self.start()
        busy = JOURNAL.open("ab")
        # Plus long que le temps laissé à la dernière réponse, avant que le processus s'arrête.
        threading.Timer(0.8, busy.close).start()
        word.Quit(0)
        self.assertEqual(read_journal()[-1]["member"], "Quit")

    def test_limits_the_size_of_the_journal(self):
        with JOURNAL.open("ab") as file:
            file.write(b" " * 5 * 2**20 + b"\n")
        self.start()
        self.assertEqual([line["member"] for line in read_journal()], ["CreateInstance"])
        self.assertGreater(PREVIOUS_JOURNAL.stat().st_size, 5 * 2**20)


if __name__ == "__main__":
    unittest.main()
