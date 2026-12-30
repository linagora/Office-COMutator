"""Tests de l'adaptateur COM, tel que le voit une application cliente.

Usage, sous Windows, une fois l'adaptateur COM compilé : python -X utf8 tests/test_com.py
Ils ajoutent ses clés de registre pour le compte courant, et par moments celle du nom de Word, puis les retirent.
PrintTest ajoute aussi des imprimantes d'essai, en met une par défaut, et suspend une minute le service d'impression de
Windows : il lui faut un compte administrateur. Le proxy est le vrai, devant un faux moteur.
"""

import contextlib
import ctypes
import datetime
import decimal
import functools
import http.server
import itertools
import json
import os
import re
import secrets
import shutil
import socket
import ssl
import stat
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import winreg
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pythoncom
import win32api
import win32com.client
import win32con
import win32file
import win32gui
import win32print
import win32process
import win32security
import win32service
from damaged_docx import as_kind, with_zeros
from drawn_pages import RESOLUTION, TOLERANCE, largest_difference, read_bmp, read_ppm, reduce
from installed_adapter import (
    CLIENT,
    CLSID,
    COMPILED_ADAPTER,
    FOLDER,
    JOURNAL,
    PATIENTS,
    PREVIOUS_JOURNAL,
    PROG_ID,
    ROOT,
    SETTINGS,
    TEMPLATE,
    TYPING_CLIENT,
    WORD_KEY,
    read_registry,
    refuse_if_installed,
    registered_keys,
    running_adapters,
    stop_adapters,
    traced_command,
    wait_until,
    word_calls,
    write_changed_client,
)
from ipp_printer import IppPrinter
from old_doc import old_doc
from pdf_objects import A4, blank_pages
from printing_answers import PRINT_ACTIVE, print_only
from probe_objects import OPEN
from probe_word import OMITTED, execute_only
from win32com.shell import shell, shellcon
from word_answers import ACCOUNT, EMPTY, SAVE_METHODS, network_drive, through_drive, through_network

sys.path.insert(0, str(ROOT / "scripts"))

from find_missing_members import INTERFACES_FILE, read_interfaces  # noqa: E402

RENDERED = ROOT / "fixtures" / "pdf"
VERSION = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
WINDOWS_DOCUMENTS = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_PERSONAL, None, 0))
TOKEN = secrets.token_hex(32)
MAX_SIZE_MB = 50
ANOTHER_CLSID = "{00000000-0000-0000-0000-000000000001}"

# Les numéros de Word : une application cliente peut les employer sans les demander.
VISIBLE, DISPLAY_ALERTS, QUIT, EXPORT, PRINT_OUT = 23, 94, 1105, 552, 446
METHOD, READ, WRITE = pythoncom.DISPATCH_METHOD, pythoncom.DISPATCH_PROPERTYGET, pythoncom.DISPATCH_PROPERTYPUT

WD_EXPORT_FORMAT_PDF = 17
WD_FIND_CONTINUE = 1
WD_FIND_STOP = 0
WD_FORMAT_DOCUMENT = 0
WD_FORMAT_DOCUMENT_DEFAULT = 16
WD_FORMAT_PDF = 17
WD_FORMAT_XML_DOCUMENT = 12
WD_REPLACE_ALL = 2
WD_REPLACE_NONE = 0
WD_REPLACE_ONE = 1
WD_STORY = 6

# Ce que le moteur accepte à chaque position quand il cherche {{nom}} sans respecter la casse.
ANY_CASE = ["{", "{", "nN", "oO", "mM", "}", "}"]
BIRTH = datetime.datetime(1950, 3, 15, tzinfo=datetime.UTC)

VBSCRIPT = """
Set word = CreateObject("Comutator.Application")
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
$word = New-Object -ComObject Comutator.Application
"$([int]$word.Visible) $($word.DisplayAlerts)"
$word.Visible = $true
$word.DisplayAlerts = -1
"$([int]$word.Visible) $($word.DisplayAlerts)"
$word.Quit([ref]0)
try { $word.Quit([ref]0) } catch { "{0:X}" -f $_.Exception.GetBaseException().HResult }
"""
# Le document actif, un document par sa place puis par son nom, et la fermeture de tous dans une boucle.
FIND_DOCUMENTS = {
    "vbs": """
Set word = CreateObject("Comutator.Application")
Set documents = word.Documents
documents.Open WScript.Arguments(0), False, True
documents.Open WScript.Arguments(1), False, True
documents.Add WScript.Arguments(2)
found = word.ActiveDocument.Name & " " & word.Documents(1).Name & " " & word.Documents("A.docx").Name
WScript.Echo word.Version, documents.Count, found
For Each document In documents
    WScript.Echo document
    document.Close 0
Next
WScript.Echo documents.Count
word.Quit 0
""",
    "ps1": """
param($first, $second, $template)
$word = New-Object -ComObject Comutator.Application
$documents = $word.Documents
[void]$documents.Open($first, $false, $true)
[void]$documents.Open($second, $false, $true)
[void]$documents.Add($template)
$found = $word.ActiveDocument.Name, $documents.Item(1).Name, $documents.Item("A.docx").Name
"$($word.Version) $($documents.Count) $found"
foreach ($document in $documents) {
    $document.Name
    $document.Close(0)
}
$documents.Count
$word.Quit(0)
""",
}
# Écrit comme une macro enregistrée dans Word. « Is Nothing » échouerait sur une valeur vide.
REPLACE_IN_SELECTION = """
Set word = CreateObject("Comutator.Application")
WScript.Echo word.Selection Is Nothing
word.Documents.Open WScript.Arguments(0), False, True
word.Selection.Find.ClearFormatting
word.Selection.Find.Replacement.ClearFormatting
With word.Selection.Find
    .Text = "{{nom}}"
    .Replacement.Text = "Dupont"
    .Forward = True
    .Wrap = 1
    .Format = False
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchSoundsLike = False
    .MatchAllWordForms = False
End With
word.Selection.Find.Execute , , , , , , , , , , 2
WScript.Echo word.Selection.Find.Found
word.ActiveDocument.SaveAs2 WScript.Arguments(1), 12
word.ActiveDocument.Close
word.Quit
"""
# Compte un repère comme le ferait une macro. VBScript envoie des entiers courts.
COUNT_WITH_THE_SELECTION = """
Set word = CreateObject("Comutator.Application")
word.Documents.Open WScript.Arguments(0), False, True
word.Selection.HomeKey 6, 0
word.Selection.Find.Text = "{{nom}}"
found = 0
Do While word.Selection.Find.Execute
    found = found + 1
Loop
word.Selection.HomeKey 6
word.Selection.Find.Execute , , , , , , , , , , 0
WScript.Echo found, word.Selection.Find.Found
word.Quit
"""
# .NET est le seul de ces programmes à savoir donner un argument par son nom.
CALL_BY_NAME = """
param([string]$template, [string]$output)
function Call($target, $method, $arguments) {
    $values, $names = [object[]]@($arguments.Values), [string[]]@($arguments.Keys)
    [System.__ComObject].InvokeMember($method, "InvokeMethod", $null, $target, $values, $null, $null, $names)
}
$word = New-Object -ComObject Comutator.Application
$document = Call $word.Documents "Open" ([ordered]@{ readonly = $true; FileName = $template })
Call $document.Content.Find "Execute" ([ordered]@{ Replace = 2; replacewith = "Dupont"; FindText = "{{nom}}" })
Call $document "SaveAs2" ([ordered]@{ FileFormat = 12; FileName = "$output.docx" })
Call $document "ExportAsFixedFormat" ([ordered]@{ ExportFormat = 17; OutputFileName = "$output.pdf" })
Call $document "Close" @{ SaveChanges = 0 }
Call $word "Quit" @{ SaveChanges = 0 }
"""
# L'appel et l'attente d'une macro enregistrée dans Word, avec les noms de ses treize arguments.
PRINT_LIKE_A_MACRO = """
param([string]$first, [string]$last)
$word = New-Object -ComObject Comutator.Application
foreach ($file in $first, $last) { $null = $word.Documents.Open($file) }
$word.Documents.Item((Split-Path $first -Leaf)).Activate()
$arguments = [ordered]@{
    FileName = ""; Range = 0; Item = 7; Copies = 1; Pages = ""; PageType = 0; Collate = $true; Background = $true
    PrintToFile = $false; PrintZoomColumn = 0; PrintZoomRow = 0; PrintZoomPaperWidth = 0; PrintZoomPaperHeight = 0
}
$values, $names = [object[]]@($arguments.Values), [string[]]@($arguments.Keys)
[System.__ComObject].InvokeMember("PrintOut", "InvokeMethod", $null, $word, $values, $null, $null, $names)
while ($word.BackgroundPrintingStatus -ne 0) { Start-Sleep 1 }
$word.Quit(0)
"""
# Il sait aussi donner la valeur d'une cellule Excel qui affiche #N/A. pywin32 en ferait un argument omis.
EXECUTE_WITH_AN_ERROR = """
param($template)
$word = New-Object -ComObject Comutator.Application
$document = $word.Documents.Open($template, $false, $true)
$cell = [System.Runtime.InteropServices.ErrorWrapper]::new(-2146826246)
$values, $names = @(2, $cell, "{{nom}}"), @("Replace", "ReplaceWith", "FindText")
$find = $document.Content.Find
try { [System.__ComObject].InvokeMember("Execute", "InvokeMethod", $null, $find, $values, $null, $null, $names) }
catch { $cause = $_.Exception.GetBaseException(); "{0:X} {1}" -f $cause.HResult, $cause.Message }
$word.Quit(0)
"""

# Les mêmes appels que client/generate.py, dans ces deux langages.
FILL_WITH_VBSCRIPT = """
Set word = CreateObject("Comutator.Application")
word.Visible = False
word.DisplayAlerts = 0
Set patients = CreateObject("Scripting.FileSystemObject").OpenTextFile(WScript.Arguments(1))
fields = Split(patients.ReadLine, ",")
Do Until patients.AtEndOfStream
    values = Split(patients.ReadLine, ",")
    Set document = word.Documents.Open(WScript.Arguments(0), False, True)
    For i = 0 To UBound(fields)
        Set find = document.Content.Find
        find.ClearFormatting
        find.Replacement.ClearFormatting
        find.Execute "{{" & fields(i) & "}}", True, False, False, False, False, True, 0, False, values(i), 2
    Next
    output = WScript.Arguments(2) & "\\" & values(1) & "_" & values(0)
    document.SaveAs2 output & ".docx", 12
    document.ExportAsFixedFormat output & ".pdf", 17
    document.Close 0
Loop
word.Quit 0
"""
FILL_WITH_POWERSHELL = """
param($template, $patients, $folder)
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Comutator.Application
$word.Visible = $false
$word.DisplayAlerts = 0
foreach ($patient in Import-Csv $patients) {
    $document = $word.Documents.Open($template, $false, $true)
    foreach ($field in $patient.PSObject.Properties) {
        $find = $document.Content.Find
        $find.ClearFormatting()
        $find.Replacement.ClearFormatting()
        $text = "{{$($field.Name)}}"
        [void]$find.Execute($text, $true, $false, $false, $false, $false, $true, 0, $false, $field.Value, 2)
    }
    $output = "$folder\\$($patient.nom)_$($patient.prenom)"
    $document.SaveAs2("$output.docx", 12)
    $document.ExportAsFixedFormat("$output.pdf", 17)
    $document.Close(0)
}
$word.Quit(0)
"""

# Une date donnée à Execute dans une variable, puis à une propriété avec une heure.
REPLACE_WITH_DATES = {
    "vbs": """
Set word = CreateObject("Comutator.Application")
Set document = word.Documents.Open(WScript.Arguments(0), False, True)
birth = DateSerial(1950, 3, 15)
Set find = document.Content.Find
find.Execute "{{nom}}", True, False, False, False, False, True, 0, False, birth, 2
find.Replacement.Text = birth + TimeSerial(9, 5, 7)
find.Execute "{{prenom}}", True, False, False, False, False, True, 0, False, , 2
document.SaveAs2 WScript.Arguments(1), 12
document.Close 0
word.Quit 0
""",
    "ps1": """
param($template, $output)
$word = New-Object -ComObject Comutator.Application
$document = $word.Documents.Open($template, $false, $true)
$find = $document.Content.Find
$birth = [datetime]"1950-03-15"
[void]$find.Execute("{{nom}}", $true, $false, $false, $false, $false, $true, 0, $false, $birth, 2)
$find.Replacement.Text = [datetime]"1950-03-15 09:05:07"
$omitted = [Type]::Missing
[void]$find.Execute("{{prenom}}", $true, $false, $false, $false, $false, $true, 0, $false, $omitted, 2)
$document.SaveAs2($output, 12)
$document.Close(0)
$word.Quit(0)
""",
}

# Des applications clientes qui n'appellent pas Quit. La première attend d'être arrêtée.
WAIT_TO_BE_KILLED = """
import sys, time, win32com.client
word = win32com.client.DispatchEx("Comutator.Application")
document = word.Documents.Open(sys.argv[1], False, True)
print("prêt", flush=True)
while sys.argv[2] == "occupée":
    document.Content.Find.Execute("{{nom}}", True, False, False, False, False, True, 0, False, "Dupont", 2)
time.sleep(600)
"""
GIVE_THE_APPLICATION_AND_WAIT = """
import time, pythoncom, win32com.client
word = win32com.client.DispatchEx("Comutator.Application")._oleobj_
stream = pythoncom.CreateStreamOnHGlobal()
pythoncom.CoMarshalInterface(
    stream, pythoncom.IID_IDispatch, word, pythoncom.MSHCTX_LOCAL, pythoncom.MSHLFLAGS_NORMAL
)
size = stream.Seek(0, 1)
stream.Seek(0, 0)
print(stream.Read(size).hex(), flush=True)
time.sleep(600)
"""
FORGET_TO_QUIT = {
    "vbs": """
Set word = CreateObject("Comutator.Application")
Set document = word.Documents.Open(WScript.Arguments(0), False, True)
""",
    "ps1": """
param($template)
$word = New-Object -ComObject Comutator.Application
$document = $word.Documents.Open($template, $false, $true)
""",
}

# Dessine chaque page d'un PDF avec le lecteur de Windows, en images BMP. PowerShell ne sait pas attendre WinRT seul.
DRAW_WITH_WINDOWS = """
param($pdf, $folder, $resolution)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$waits = [WindowsRuntimeSystemExtensions].GetMethods() | Where-Object Name -eq "AsTask" |
    Where-Object { $_.GetParameters().Count -eq 1 }
$waitForResult = $waits | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' }
$waitForEnd = $waits | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq "IAsyncAction" }
$source = [IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream([IO.File]::OpenRead($pdf))
$reading = [Windows.Data.Pdf.PdfDocument]::LoadFromStreamAsync($source)
$document = $waitForResult.MakeGenericMethod([Windows.Data.Pdf.PdfDocument]).Invoke($null, @($reading)).Result
for ($number = 0; $number -lt $document.PageCount; $number++) {
    $page = $document.GetPage($number)
    $options = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $options.DestinationWidth = [Math]::Round($page.Size.Width / 96 * $resolution)
    $options.DestinationHeight = [Math]::Round($page.Size.Height / 96 * $resolution)
    $options.BitmapEncoderId = "69be8bb4-d66d-47c8-865a-ed1589433782"
    $image = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $waitForEnd.Invoke($null, @($page.RenderToStreamAsync($image, $options))).Wait()
    $file = [IO.File]::Create((Join-Path $folder ("{0:d4}.bmp" -f $number)))
    [IO.WindowsRuntimeStreamExtensions]::AsStream($image).CopyTo($file)
    $file.Close()
}
"""


# Deux imprimantes de Windows. Chacune écrit dans un fichier du dossier donné, au lieu de demander son nom, et garde ses
# travaux dans sa file. Le nom de la seconde ressemble à celui de la première suivi d'un port.
PRINTER = "Essai d'Office-COMutator"
OTHER_PRINTER = f"{PRINTER} on autre"
ADD_PRINTERS = """
param($folder, $first, $second)
$ErrorActionPreference = "Stop"
Add-PrinterDriver "Microsoft Print To PDF"
foreach ($name in $first, $second) {
    $file = Join-Path $folder "$name.pdf"
    Add-PrinterPort $file
    Add-Printer $name -DriverName "Microsoft Print To PDF" -PortName $file -KeepPrintedJobs
    Set-PrintConfiguration $name -PaperSize A4
}
"""
REMOVE_PRINTERS = """
param($folder, $first, $second)
$ErrorActionPreference = "Stop"
$first, $second | ForEach-Object { Remove-Printer $_ }
# Windows tient parfois un port plus longtemps que son imprimante.
Restart-Service Spooler -Force
$first, $second | ForEach-Object { Remove-PrinterPort (Join-Path $folder "$_.pdf") }
"""
# Une imprimante du réseau, avec le pilote que Windows a pour toutes celles d'aujourd'hui.
NETWORK_PRINTER = "Essai en réseau d'Office-COMutator"
ADD_NETWORK_PRINTER = """
param($name, $address)
$ErrorActionPreference = "Stop"
Add-Printer -Name $name -IppURL $address
"""
REMOVE_NETWORK_PRINTER = """
param($name)
$ErrorActionPreference = "Stop"
Get-PrintJob $name | Remove-PrintJob
Remove-Printer $name
"""


def run(*command, **options):
    command = list(map(str, command))
    done = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace", **options)
    if done.returncode:
        raise RuntimeError(f"{command} : {done.stdout}{done.stderr}")
    return done.stdout.strip().splitlines()


def run_script(system, extension, script, *arguments):
    """Lance un script avec le programme de Windows qui le lit, en version 64 (System32) ou 32 bits (SysWOW64)."""
    programs = {
        "vbs": ("cscript.exe", "//nologo"),
        "ps1": (r"WindowsPowerShell\v1.0\powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"),
    }
    program, *options = programs[extension]
    with tempfile.TemporaryDirectory() as folder:
        file = Path(folder, f"script.{extension}")
        file.write_text(script, encoding="utf-8")
        return run(Path(os.environ["SystemRoot"], system, program), *options, file, *arguments)


def in_each_program(function):
    """Appelle une fonction pour chaque programme qui lit des scripts, en 64 et en 32 bits, tous en même temps."""
    programs = [(system, extension) for system in ("System32", "SysWOW64") for extension in ("vbs", "ps1")]
    with ThreadPoolExecutor(4) as pool:
        return dict(zip(programs, pool.map(lambda program: function(*program), programs), strict=True))


class Service:
    """Le proxy, dans un autre processus, et les lignes de son journal."""

    def __init__(self, max_silence_seconds=3600):
        # Plus long que tous les tests : une session abandonnée par l'un ne doit pas expirer pendant un autre.
        limits = {"MAX_SIZE_MB": MAX_SIZE_MB, "MAX_OPERATION_SECONDS": 60, "MAX_SILENCE_SECONDS": max_silence_seconds}
        settings = {"COMUTATOR_TOKEN": TOKEN} | {f"COMUTATOR_{name}": str(value) for name, value in limits.items()}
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

    @contextlib.contextmanager
    def operations(self):
        """Relève ce que le proxy fait pour une seule application, jusqu'à ce qu'elle soit quittée.

        Les connexions coupées et les demandes répétées n'y figurent pas.
        """
        start, done = len(self.log), []
        yield done
        wait_until(lambda: any(entry.get("operation") == "quit" for entry in self.log[start:]))
        kept = ("operation", "document", "bytes", "count", "result")
        applied = [entry for entry in self.log[start:] if "operation" in entry and "repeated" not in entry]
        done += [{key: entry.get(key) for key in kept} for entry in applied]


class Relay:
    """Passe entre l'adaptateur COM et le proxy. Garde les demandes, et peut gâcher un échange ou tout couper.

    `faults` dit ce qui arrive à chaque échange : None, « réponse perdue », ou l'un des accidents que nomme `exchange`.
    """

    def __init__(self, service, faults=()):
        self.service, self.faults = service, iter(faults)
        self.requests, self.callers = [], []
        self.port = 0
        self.start()

    def start(self):
        """Attend des connexions, sur le même port après un arrêt."""
        self.server = socket.create_server(("127.0.0.1", self.port))
        self.port = self.server.getsockname()[1]
        threading.Thread(target=self.accept, args=(self.server,), daemon=True).start()

    def stop(self):
        """Rend le proxy injoignable, comme s'il était arrêté."""
        self.server.close()
        for caller in self.callers:
            with contextlib.suppress(OSError):
                caller.shutdown(socket.SHUT_RDWR)

    def accept(self, server):
        with contextlib.suppress(OSError):
            while True:
                caller, _ = server.accept()
                self.callers.append(caller)
                threading.Thread(target=self.serve, args=(caller,), daemon=True).start()

    def serve(self, caller):
        """Passe les demandes d'une connexion, jusqu'au premier accident."""
        proxy = socket.create_connection(("127.0.0.1", self.service.port))
        with contextlib.suppress(OSError), caller, proxy, caller.makefile("rb") as requests:
            while request := self.read_message(requests):
                self.requests.append(request)
                fault = next(self.faults, None)
                self.exchange(request, caller, proxy, fault)
                if fault:
                    break

    @staticmethod
    def read_message(source):
        """Lit une demande ou une réponse entière. Ne renvoie rien si la connexion est fermée."""
        head = b""
        while not head.endswith(b"\r\n\r\n"):
            line = source.readline()
            if not line:
                return b""
            head += line
        return head + source.read(int(re.search(rb"(?i)\r\nContent-Length: *([0-9]+)", head)[1]))

    def exchange(self, request, caller, proxy, fault):
        if fault == "demande perdue":
            return
        if fault == "demande coupée":
            proxy.sendall(request[:-1])
            return
        proxy.sendall(request)
        with proxy.makefile("rb") as answers:
            answer = self.read_message(answers)
        match fault:
            case None:
                caller.sendall(answer)
            case "réponse coupée":
                caller.sendall(answer[:-1])
            case "réponse lente":
                # Les en-têtes d'un coup, puis un octet toutes les 5 secondes.
                start = answer.index(b"\r\n\r\n") + 4
                caller.sendall(answer[:start])
                for i in range(start, len(answer)):
                    time.sleep(5)
                    caller.sendall(answer[i : i + 1])


class StubService:
    """Un faux service qui accepte toute ouverture et annonce la version qu'on lui donne.

    Il garde le corps JSON de chaque ouverture reçue, pour vérifier ce que l'adaptateur COM annonce. Il sert à essayer
    la poignée de main de version avec une version simulée plus ancienne ou plus récente, sans vrai moteur.
    """

    def __init__(self, version, tls=None):
        self.version, self.creates = version, []
        stub = self

        class Handler(http.server.BaseHTTPRequestHandler):
            protocol_version = "HTTP/1.1"

            def answer(self, body):
                raw = json.dumps(body).encode()
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)

            def do_PUT(self):
                body = self.rfile.read(int(self.headers.get("Content-Length", 0)))
                stub.creates.append(json.loads(body or b"{}"))
                self.answer({"version": stub.version})

            def do_POST(self):
                self.rfile.read(int(self.headers.get("Content-Length", 0)))
                self.answer({})

            def do_GET(self):
                self.answer({"ready": True, "version": stub.version})

            def log_message(self, *arguments):
                """N'écrit rien sur la sortie d'erreur."""

        class QuietServer(http.server.ThreadingHTTPServer):
            def handle_error(self, *arguments):
                """L'adaptateur COM ferme la connexion en s'arrêtant : ce n'est pas une erreur du stub."""

        self.server = QuietServer(("127.0.0.1", 0), Handler)
        if tls is not None:
            context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
            context.load_cert_chain(tls / "cert.pem", tls / "key.pem")
            self.server.socket = context.wrap_socket(self.server.socket, server_side=True)
        self.port = self.server.server_address[1]
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def stop(self):
        self.server.shutdown()


def write_settings(**changes):
    """Écrit les réglages de l'adaptateur COM, sauf ceux qui valent None."""
    settings = {"COMUTATOR_URL": f"http://127.0.0.1:{SERVICE.port}", "COMUTATOR_TOKEN": TOKEN} | changes
    lines = ["# Réglages d'essai", "", *(f"{name}={value}" for name, value in settings.items() if value)]
    SETTINGS.write_text("\n".join(lines), encoding="utf-8")


def file_version(path):
    """La version que Windows montre dans les propriétés d'un fichier."""
    powershell = Path(os.environ["SystemRoot"], "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
    done = subprocess.run(
        [powershell, "-NoProfile", "-Command", f"(Get-Item '{path}').VersionInfo.ProductVersion"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
    )
    return done.stdout.strip()


def read_journal_raw():
    """Toutes les lignes du journal de l'adaptateur COM, la ligne de démarrage comprise."""
    if not JOURNAL.exists():
        return []
    return [json.loads(line) for line in JOURNAL.read_text(encoding="utf-8").splitlines()]


def read_journal():
    """Lignes d'appel du journal de l'adaptateur COM, sans la ligne de démarrage (version)."""
    return [line for line in read_journal_raw() if "event" not in line]


def visible_windows():
    """Numéros des processus qui ont une fenêtre visible."""
    found = set()

    def look(window, _):
        if win32gui.IsWindowVisible(window):
            found.add(win32process.GetWindowThreadProcessId(window)[1])

    win32gui.EnumWindows(look, None)
    return found


def remove_files():
    for file in (SETTINGS, JOURNAL, PREVIOUS_JOURNAL):
        file.unlink(missing_ok=True)


def read_files(folder):
    return {file.name: file.read_bytes() for file in Path(folder).iterdir()}


def read_orders(file):
    """Relève les ordres que le moteur a reçus pour un document, qui commence par eux : leur nom, puis leur contenu."""
    orders, _ = json.JSONDecoder().raw_decode(Path(file).read_text(encoding="latin-1"))
    return orders


def read_replacements(file):
    """Relève les remplacements que le moteur a reçus : caractères acceptés à chaque position, et valeur."""
    return [(order["find"], *order["paragraphs"]) for action, order in read_orders(file) if action == "replace"]


def draw_with_windows(pdf):
    """Dessine les pages d'un PDF avec le lecteur de Windows."""
    with tempfile.TemporaryDirectory() as folder:
        file = Path(folder, "document.pdf")
        file.write_bytes(pdf)
        run_script("System32", "ps1", DRAW_WITH_WINDOWS, file, folder, RESOLUTION)
        return [read_bmp(image.read_bytes()) for image in sorted(Path(folder).glob("*.bmp"))]


def read_sheet(image):
    """Donne la largeur et la hauteur d'une feuille, puis la gauche, le haut et le côté de sa marque, en points."""
    width, height, pixels = image
    # Le rouge suffit : la marque est noire.
    rows = [pixels[3 * width * y : 3 * width * (y + 1) : 3] for y in range(height)]
    top = next(y for y, row in enumerate(rows) if min(row) < 128)
    dark = [x for x, color in enumerate(rows[top]) if color < 128]
    return [count * 72 / RESOLUTION for count in (width, height, dark[0], top, len(dark))]


def read_answers(lines, with_seen=False):
    """Relève les réponses qu'écrit word_answers.py. Sauf demande, ce que Word est seul à montrer n'y est pas."""
    answers = {}
    for line in lines:
        answer = json.loads(line)
        if not with_seen:
            answer.pop("seen", None)
        answers[answer.pop("case")] = answer
    return answers


def replace(document, text, value):
    """Remplace comme l'application cliente, et dit si le repère a été trouvé."""
    options = True, False, False, False, False, True, WD_FIND_STOP, False
    return document.Content.Find.Execute(text, *options, value, WD_REPLACE_ALL)


@contextlib.contextmanager
def named_word():
    """Donne aussi à l'adaptateur COM le nom de Word, le temps d'un essai."""
    run(COMPILED_ADAPTER / "register-as-word.cmd")
    try:
        yield
    finally:
        run(COMPILED_ADAPTER / "unregister-as-word.cmd")


@contextlib.contextmanager
def suspended_spooler():
    """Donne une fonction qui suspend le service d'impression de Windows, et le relance à la fin."""
    rights = win32con.TOKEN_ADJUST_PRIVILEGES | win32con.TOKEN_QUERY
    token = win32security.OpenProcessToken(win32api.GetCurrentProcess(), rights)
    privilege = win32security.LookupPrivilegeValue(None, win32security.SE_DEBUG_NAME)
    win32security.AdjustTokenPrivileges(token, False, [(privilege, win32con.SE_PRIVILEGE_ENABLED)])
    services = win32service.OpenSCManager(None, None, win32service.SC_MANAGER_CONNECT)
    service = win32service.OpenService(services, "Spooler", win32service.SERVICE_QUERY_STATUS)
    number = win32service.QueryServiceStatusEx(service)["ProcessId"]
    suspend_and_resume = 0x800
    spooler = win32api.OpenProcess(suspend_and_resume, False, number)
    try:
        yield lambda: ctypes.windll.ntdll.NtSuspendProcess(int(spooler))
    finally:
        ctypes.windll.ntdll.NtResumeProcess(int(spooler))


@contextlib.contextmanager
def lasting_default_printer():
    """Empêche Windows de changer l'imprimante par défaut pour la dernière employée, comme le fait Windows 11."""
    windows, name = r"Software\Microsoft\Windows NT\CurrentVersion\Windows", "LegacyDefaultPrinterMode"
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, windows, access=winreg.KEY_ALL_ACCESS) as key:
        try:
            former, kind = winreg.QueryValueEx(key, name)
        except FileNotFoundError:
            former = None
        winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, 1)
        try:
            yield
        finally:
            if former is None:
                winreg.DeleteValue(key, name)
            else:
                winreg.SetValueEx(key, name, 0, kind, former)


@contextlib.contextmanager
def word_key(keys):
    """Ajoute au compte, le temps d'un essai, une clé au nom de Word avec ces sous-clés, comme un autre programme."""
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, WORD_KEY) as key:
        for name, value in keys.items():
            winreg.SetValue(key, name, winreg.REG_SZ, value)
    try:
        yield
    finally:
        run("reg", "delete", rf"HKCU\{WORD_KEY}", "/f")


def setUpModule():
    global SERVICE
    refuse_if_installed()
    if read_registry(WORD_KEY)[WORD_KEY] is not None:
        sys.exit(rf"Ces tests effaceraient la clé HKCU\{WORD_KEY} de ce compte.")
    SERVICE = Service()
    unittest.addModuleCleanup(SERVICE.process.kill)
    FOLDER.mkdir(exist_ok=True)
    unittest.addModuleCleanup(remove_files)
    write_settings()
    unittest.addModuleCleanup(run, COMPILED_ADAPTER / "unregister.cmd")
    run(COMPILED_ADAPTER / "register.cmd")


class ComTest(unittest.TestCase):
    def setUp(self):
        # Fait en dernier : quel que soit le test, aucun processus ne doit rester.
        self.addCleanup(self.assertAdapterStops)

    def start(self):
        """Demande l'objet Application, qui sera quitté à la fin du test."""
        word = win32com.client.DispatchEx(PROG_ID)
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
        # Une AttributeError vient de pywin32, quand il ne peut plus demander le numéro de Quit.
        with contextlib.suppress(pythoncom.com_error, AttributeError):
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

    def assertAdapterStops(self, seconds=10):
        # Arrêté de force, sinon : tous les tests suivants échoueraient aussi.
        self.assertTrue(stop_adapters(seconds), "un adaptateur COM reste ouvert")


class VersionTest(ComTest):
    def test_the_file_carries_the_version(self):
        """Les propriétés de PocWord.exe portent la version du dépôt."""
        self.assertEqual(file_version(COMPILED_ADAPTER / "PocWord.exe"), VERSION)

    def test_the_adapter_logs_its_version_when_it_starts(self):
        """Le journal de l'adaptateur COM annonce son démarrage et sa version."""
        start = len(read_journal_raw())
        self.start()
        self.assertTrue(
            wait_until(
                lambda: any(
                    line.get("event") == "start" and line.get("version") == VERSION
                    for line in read_journal_raw()[start:]
                )
            )
        )

    def use_stub(self, version):
        """Place devant l'adaptateur COM un faux service qui annonce cette version, et le renvoie."""
        stub = StubService(version)
        self.addCleanup(stub.stop)
        self.addCleanup(write_settings)
        write_settings(COMUTATOR_URL=f"http://127.0.0.1:{stub.port}")
        return stub

    def test_announces_its_version_when_it_opens_a_session(self):
        """L'ouverture de session porte le numéro de version de l'adaptateur COM."""
        stub = self.use_stub(VERSION)
        self.start()
        self.assertTrue(wait_until(lambda: stub.creates))
        self.assertEqual(stub.creates[-1].get("version"), VERSION)

    def test_refuses_a_service_older_than_itself(self):
        """Une mise à jour commence par le service : l'adaptateur COM refuse un service plus ancien, avec son code."""
        major, minor, _ = (int(part) for part in VERSION.split("."))
        self.use_stub(f"{major}.{minor - 1}.0" if minor else f"{major - 1}.0.0")
        # À la création de l'objet COM, hors d'un appel de méthode, l'erreur revient par son seul code, sans EXCEPINFO.
        with self.assertFails(0x80004005):
            win32com.client.DispatchEx(PROG_ID)

    def test_accepts_a_service_newer_than_itself(self):
        """Un service plus récent va : c'est l'ordre d'une mise à jour. L'objet Application répond donc."""
        major, minor, _ = (int(part) for part in VERSION.split("."))
        self.use_stub(f"{major}.{minor + 1}.0")
        self.assertEqual(self.start().Version, "16.0")


class EncryptionTest(ComTest):
    """L'adaptateur COM vérifie le certificat du service avec les autorités de Windows, sans réglage pour le couper."""

    def test_refuses_a_certificate_it_cannot_trust(self):
        """Devant un service au certificat auto-signé, qu'aucune autorité ne connaît, la liaison échoue sans rien envoyer."""
        stub = StubService(VERSION, tls=ROOT / "fixtures" / "tls")
        self.addCleanup(stub.stop)
        self.addCleanup(write_settings)
        write_settings(COMUTATOR_URL=f"https://127.0.0.1:{stub.port}")
        # Le refus arrive à la création de l'objet COM ; après ~30 s de tentatives, rien n'est parti au faux service.
        with self.assertRaises(pythoncom.com_error):
            win32com.client.DispatchEx(PROG_ID)
        self.assertEqual(stub.creates, [])


class RegistrationTest(unittest.TestCase):
    def read_without_adapter(self):
        """Relève le registre du compte, l'adaptateur COM retiré le temps de le faire."""
        run(COMPILED_ADAPTER / "unregister.cmd")
        found = read_registry()
        run(COMPILED_ADAPTER / "register.cmd")
        return found

    def test_adds_two_keys_and_removes_them(self):
        before = self.read_without_adapter()
        during = read_registry()
        after = self.read_without_adapter()

        self.assertEqual(after, before)
        self.assertEqual({key: during[key] for key in before}, before)
        added = {key: during[key] for key in during if key not in before}
        self.assertEqual(added, registered_keys(COMPILED_ADAPTER))

    def test_adds_one_key_for_the_name_of_word_and_removes_it(self):
        before = read_registry()
        with named_word():
            during = read_registry()
        self.assertEqual(during, before | {WORD_KEY: [], rf"{WORD_KEY}\CLSID": [("", CLSID, winreg.REG_SZ)]})
        self.assertEqual(read_registry(), before)

    def assertCommandFails(self, command, reason):
        """Vérifie qu'une commande échoue, dit pourquoi, et ne change rien au registre."""
        before = read_registry()
        with self.assertRaisesRegex(RuntimeError, re.escape(reason)):
            run(COMPILED_ADAPTER / command)
        self.assertEqual(read_registry(), before)

    def test_refuses_the_name_of_word_without_the_com_adapter(self):
        """Ce nom ne mènerait à rien, et Word ne répondrait plus."""
        run(COMPILED_ADAPTER / "unregister.cmd")
        self.addCleanup(run, COMPILED_ADAPTER / "register.cmd")
        self.assertCommandFails("register-as-word.cmd", "Lancer d'abord register.cmd.")

    def test_refuses_the_name_of_word_if_the_account_has_its_key(self):
        for keys in ({"CLSID": ANOTHER_CLSID}, {"CLSID": CLSID}, {}):
            with self.subTest(keys), word_key(keys):
                self.assertCommandFails("register-as-word.cmd", rf"HKCU\{WORD_KEY} existe")

    def test_leaves_the_name_of_word_to_another_program(self):
        for keys in ({"CLSID": ANOTHER_CLSID}, {}):
            with self.subTest(keys), word_key(keys):
                self.assertCommandFails("unregister-as-word.cmd", "ne donne pas l'adaptateur COM")
                before = read_registry()
                after = self.read_without_adapter()
                self.assertEqual(before, after | registered_keys(COMPILED_ADAPTER))

    def test_removes_the_name_of_word_with_the_com_adapter(self):
        before = read_registry()
        with named_word():
            after = self.read_without_adapter()
        self.assertEqual(before, after | registered_keys(COMPILED_ADAPTER))


class ClientProgramTest(ComTest):
    """Les mêmes appels, depuis des programmes qui n'emploient pas COM de la même façon."""

    def test_vbscript_and_powershell_start_and_quit(self):
        gone = {"vbs": "1CE", "ps1": "800706BA"}
        scripts = {"vbs": VBSCRIPT, "ps1": POWERSHELL}
        answers = in_each_program(lambda system, extension: run_script(system, extension, scripts[extension]))
        for (system, extension), answer in answers.items():
            with self.subTest(system=system, extension=extension):
                self.assertEqual(answer, ["0 0", "1 -1", gone[extension]])

    def test_vbscript_and_powershell_find_an_open_document(self):
        with tempfile.TemporaryDirectory() as folder:
            templates = [shutil.copy(TEMPLATE, Path(folder, name)) for name in ("a.docx", "b.docx")]
            answers = in_each_program(
                lambda system, extension: run_script(system, extension, FIND_DOCUMENTS[extension], *templates, TEMPLATE)
            )
        found = "16.0 3 Document1 Document1 a.docx"
        for (system, extension), answer in answers.items():
            with self.subTest(system=system, extension=extension):
                self.assertEqual(answer, [found, "Document1", "b.docx", "a.docx", "0"])

    def test_vbscript_replaces_in_the_selection(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder, "a.docx")
            self.assertEqual(run_script("System32", "vbs", REPLACE_IN_SELECTION, TEMPLATE, output), ["-1", "-1"])
            self.assertEqual(read_replacements(output), [(ANY_CASE, "Dupont")])

    def test_vbscript_counts_with_the_selection(self):
        """`word.Quit` seul serait refusé si la recherche avait changé le document."""
        self.assertEqual(run_script("System32", "vbs", COUNT_WITH_THE_SELECTION, TEMPLATE), ["2 -1"])

    def test_names_the_arguments(self):
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(run_script("System32", "ps1", CALL_BY_NAME, TEMPLATE, Path(folder, "a")), ["True"])
            for file in ("a.docx", "a.pdf"):
                self.assertEqual(read_replacements(Path(folder, file)), [(ANY_CASE, "Dupont")])

    def test_works_without_the_description_of_the_types(self):
        word = win32com.client.dynamic.DumbDispatch(PROG_ID)
        # pywin32 ne sait alors pas appeler Quit, même celui de Word.
        self.addCleanup(word._oleobj_.Invoke, QUIT, 0, METHOD, True, 0)
        word.Visible = True
        self.assertIs(word.Visible, True)
        with self.assertFails(0x80020009, 0x800A16E6):
            word.Quit  # noqa: B018
        self.assertIs(word.Visible, True)

    def test_fails_with_ensure_dispatch(self):
        """`scripts/find_missing_members.py` le cite donc comme un membre manquant."""
        with self.assertRaisesRegex(TypeError, "makepy"):
            win32com.client.gencache.EnsureDispatch(PROG_ID)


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
        self.assertEqual(visible_windows() & running_adapters(), set())

    def test_leaves_no_key_when_it_has_run(self):
        """Windows garde deux clés au nom de tout programme qui cherche un proxy web, hors du compte courant."""
        self.start().Quit(0)
        names = []
        tracing = r"SOFTWARE\WOW6432Node\Microsoft\Tracing"
        with contextlib.suppress(FileNotFoundError), winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, tracing) as key:
            names = [winreg.EnumKey(key, i) for i in range(winreg.QueryInfoKey(key)[0])]
        self.assertEqual([name for name in names if name.startswith("PocWord")], [])

    def test_reading_quit_does_not_quit(self):
        word = self.start()
        with self.assertFails(0x80020009, 0x800A16E6):
            word._oleobj_.Invoke(QUIT, 0, READ, True)
        self.assertIs(word.Visible, False)

    def test_refuses_a_wrong_call_like_word(self):
        word = self.start()._oleobj_
        self.assertEqual(word.GetIDsOfNames(0, "quit", "RouteDocument"), (QUIT, 2))
        for wrong, codes, call in (
            ("membre inconnu", (0x80020006,), lambda: word.GetIDsOfNames(0, "Build")),
            ("argument inconnu", (0x80020006,), lambda: word.GetIDsOfNames(0, "Quit", "Now")),
            ("numéro inconnu", (0x80020003,), lambda: word.Invoke(99999, 0, READ, True)),
            ("argument de trop", (0x8002000E,), lambda: word.Invoke(QUIT, 0, METHOD, True, 0, 0, 0, 0)),
            ("propriété appelée", (0x80020009, 0x800A16E7), lambda: word.Invoke(VISIBLE, 0, METHOD, True)),
            ("propriété lue avec un argument", (0x80020011,), lambda: word.Invoke(VISIBLE, 0, READ, True, 1)),
            ("jamais comparé", (0x80020009, 0x80004001), lambda: word.Invoke(QUIT, 0, METHOD, True, -1)),
        ):
            with self.subTest(wrong), self.assertFails(*codes):
                call()
        self.assertIs(word.Invoke(VISIBLE, 0, READ, True), False)

    def test_describes_the_members_that_the_command_knows(self):
        """`scripts/find_missing_members.py` les lit dans le code C#, sans l'adaptateur COM compilé."""
        word = self.start()
        document = word.Documents.Open(str(TEMPLATE), False, True)
        find = document.Content.Find
        described = {}
        for thing in (
            *(word, word.Options, word.Documents, document),
            *(document.Content, word.Selection, find, find.Replacement),
        ):
            types = thing._oleobj_.GetTypeInfo()
            ids = {types.GetFuncDesc(i).memid for i in range(types.GetTypeAttr().cFuncs)}
            described[types.GetDocumentation(-1)[0]] = {types.GetNames(one)[0].lower() for one in ids}
        known = read_interfaces(INTERFACES_FILE.read_text(encoding="utf-8"))
        self.assertEqual(described, {name: set(members) for name, members in known.items()})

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
        self.assertEqual(len(running_adapters()), 2)
        first.Documents.Open(str(TEMPLATE), False, True)
        for word, names in ((first, [TEMPLATE.name]), (second, [])):
            self.assertEqual([document.Name for document in word.Documents], names)
            self.assertEqual(word.Documents.Count, len(names))
        with self.assertFails(0x80020009, 0x800A1098):
            second.ActiveDocument  # noqa: B018
        with self.assertFails(0x80020009, 0x800A1040):
            second.Documents(TEMPLATE.name)
        first.Quit(0)
        self.assertTrue(wait_until(lambda: len(running_adapters()) == 1))
        self.assertIs(second.Visible, False)
        self.assertNotIn(other, SERVICE.sessions("quit"))

    def test_does_not_start_without_its_service(self):
        """Comme quand Word ne démarre pas. Le journal dit pourquoi."""
        self.addCleanup(write_settings)
        for changes, code, reason in (
            ({"COMUTATOR_TOKEN": "x" * 32}, 0x80070005, "Jeton absent ou faux."),
            ({"COMUTATOR_TOKEN": None}, 0x80070057, "COMUTATOR_TOKEN"),
            ({"COMUTATOR_URL": "localhost:9673"}, 0x80070057, "COMUTATOR_URL"),
            (None, 0x80070002, "adapter.env"),
        ):
            with self.subTest(changes):
                if changes:
                    write_settings(**changes)
                else:
                    SETTINGS.unlink()
                with self.assertFails(code):
                    win32com.client.DispatchEx(PROG_ID)
                line = read_journal()[-1]
                self.assertEqual((line["member"], line["result"]), ("CreateInstance", f"0x{code:08X}"))
                self.assertIn(reason, line["message"])


class FolderTest(ComTest):
    """Des tests qui ouvrent des documents, avec un dossier où les enregistrer."""

    def setUp(self):
        super().setUp()
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def open(self, template=TEMPLATE):
        """Ouvre un document dans une nouvelle application."""
        return self.start().Documents.Open(str(template), False, True)

    def add_relay(self, faults=()):
        """Place un relais devant le proxy, pour les applications qui seront demandées ensuite."""
        relay = Relay(SERVICE, faults)
        self.addCleanup(write_settings)
        write_settings(COMUTATOR_URL=f"http://127.0.0.1:{relay.port}")
        return relay

    def replacements(self, document):
        """Enregistre un document, et relève les remplacements que le moteur a reçus pour lui."""
        output = self.folder / "remplacements.docx"
        document.SaveAs2(str(output), WD_FORMAT_XML_DOCUMENT)
        return read_replacements(output)

    def ask(self, script, *subjects, with_seen=False):
        """Pose les questions d'un script. Donne les réponses de l'adaptateur COM, puis celles de Word."""
        fixtures = shutil.copytree(ROOT / "fixtures", self.folder / "fixtures")
        file = ROOT / "tests" / script
        ours = run(sys.executable, "-X", "utf8", file, PROG_ID, fixtures, *subjects)
        word = file.with_suffix(".jsonl").read_text(encoding="utf-8").splitlines()
        return read_answers(ours, with_seen), read_answers(word, with_seen)

    def assertUnlike(self, ours, word, different, refused):
        """Compare à Word : les réponses qui diffèrent, puis le nombre des refus. Un refus de trop se verrait aussi."""
        refusal = {"hresult": "0x80020009", "scode": "0x80004001"}
        unlike = {case: answer for case, answer in ours.items() if answer != word[case]}
        self.assertEqual({case: answer for case, answer in unlike.items() if answer != refusal}, different)
        self.assertEqual(len(unlike) - len(different), refused, unlike.keys() - different)


class FindTest(FolderTest):
    """Les propriétés d'un Find, que Word donne aux arguments omis."""

    def test_an_omitted_argument_takes_the_property_of_the_same_find(self):
        document = self.open()
        find = document.Content.Find
        find.Text, find.MatchCase, find.Replacement.Text = "{{nom}}", True, "Dupont"
        self.assertIs(execute_only(find, Replace=WD_REPLACE_ALL), True)
        # Execute écrit ses arguments dans les propriétés, qui servent à l'appel suivant.
        execute_only(find, MatchCase=False, ReplaceWith="Martin", Replace=WD_REPLACE_ALL)
        self.assertEqual((find.Text, find.MatchCase, find.Replacement.Text), ("{{nom}}", False, "Martin"))
        execute_only(find, Replace=WD_REPLACE_ALL)
        self.assertEqual(
            self.replacements(document), [(list("{{nom}}"), "Dupont"), (ANY_CASE, "Martin"), (ANY_CASE, "Martin")]
        )

    def test_refuses_a_property_never_compared_to_word(self):
        """Comme si l'application cliente l'avait donnée en argument."""
        document = self.open()
        for name, value in (("Forward", False), ("Wrap", 2), ("MatchWildcards", True), ("Format", True)):
            find = document.Content.Find
            setattr(find, name, value)
            with self.subTest(name), self.assertFails(0x80020009, 0x80004001):
                execute_only(find, FindText="{{nom}}", ReplaceWith="Dupont", Replace=WD_REPLACE_ALL)
        self.assertEqual(self.replacements(document), [])

    def test_searches_beyond_the_range_as_within_it(self):
        """Wrap=1, en argument puis en propriété. La plage est tout le corps du document : rien ne reste au-delà."""
        document = self.open()
        find = document.Content.Find
        options = {"FindText": "{{nom}}", "Replace": WD_REPLACE_ALL}
        self.assertIs(execute_only(find, **options, Wrap=WD_FIND_CONTINUE, ReplaceWith="Dupont"), True)
        self.assertEqual(find.Wrap, WD_FIND_CONTINUE)
        self.assertIs(execute_only(find, **options, ReplaceWith="Martin"), True)
        self.assertEqual(self.replacements(document), [(ANY_CASE, "Dupont"), (ANY_CASE, "Martin")])

    def test_replaces_the_same_from_any_place(self):
        """Word rend le même document avec Content, avec Range(), et avec Selection si elle est au début."""
        word = self.start()
        options = {"FindText": "{{nom}}", "Wrap": WD_FIND_CONTINUE, "Replace": WD_REPLACE_ALL}
        for name, start in {
            "Content": lambda document: document.Content,
            "Range()": lambda document: document.Range(),
            "Selection": lambda _: word.Selection,
        }.items():
            document = word.Documents.Open(str(TEMPLATE), False, True)
            find = start(document).Find
            with self.subTest(name):
                self.assertIs(execute_only(find, **options, ReplaceWith="Dupont"), True)
                self.assertIs(find.Found, True)
                self.assertEqual(self.replacements(document), [(ANY_CASE, "Dupont")])
            document.Close(0)

    def test_each_reading_of_content_gives_a_new_find(self):
        document = self.open()
        area = document.Content
        area.Find.Text = area.Find.Replacement.Text = "a"
        self.assertEqual((area.Find.Text, area.Find.Replacement.Text), ("a", "a"))
        new = document.Content.Find
        names = ("Text", "MatchCase", "MatchWholeWord", "MatchWildcards", "MatchSoundsLike", "MatchAllWordForms")
        self.assertEqual([getattr(new, name) for name in names], ["", *[False] * 5])
        self.assertEqual((new.Forward, new.Wrap, new.Format, new.Replacement.Text), (True, 0, False, ""))

    def test_converts_a_property_like_word(self):
        find = self.open().Content.Find
        for member, given, read in (
            ("Text", 12, "12"),
            ("Text", True, "True"),
            ("Text", "x" * 256, "x" * 256),
            ("Text", EMPTY, ""),
            ("MatchCase", " 1 ", True),
            ("MatchCase", False, False),
            ("MatchCase", 12, True),
            ("Forward", EMPTY, False),
            ("Wrap", 1.5, 2),
            ("Wrap", " 1 ", 1),
        ):
            with self.subTest(member, given=given):
                setattr(find, member, given)
                self.assertEqual(getattr(find, member), read)
                self.assertIs(type(getattr(find, member)), type(read))

    def test_converts_the_arguments_of_execute_like_word(self):
        document = self.open()
        for value in (12, True, EMPTY):
            find = document.Content.Find
            execute_only(find, FindText="{{nom}}", MatchCase=1, ReplaceWith=value, Replace=WD_REPLACE_ALL)
        self.assertEqual(self.replacements(document), [(list("{{nom}}"), value) for value in ("12", "-1", "")])

    def test_sends_the_text_of_the_dates_of_a_script(self):
        def fill(system, extension):
            output = self.folder / f"{system}-{extension}.docx"
            run_script(system, extension, REPLACE_WITH_DATES[extension], TEMPLATE, output)
            return read_replacements(output)

        dates = [(list("{{nom}}"), "15/03/1950"), (list("{{prenom}}"), "15/03/1950 09:05:07")]
        for program, replacements in in_each_program(fill).items():
            with self.subTest(program):
                self.assertEqual(replacements, dates)

    def test_refuses_a_wrong_property_like_word(self):
        find = self.open().Content.Find
        for target, member, value, codes in (
            (find, "MatchCase", "abc", (0x80020005,)),
            (find, "MatchCase", None, (0x80020005,)),
            (find, "Text", None, (0x80020005,)),
            (find, "Text", pythoncom.Empty, (0x8002000F,)),
            (find, "Wrap", 2**40, (0x8002000A,)),
            (find, "Wrap", 3, (0x80020009, 0x800A1200)),
        ):
            before = getattr(target, member)
            with self.subTest(member, value=value):
                with self.assertFails(*codes):
                    setattr(target, member, value)
                self.assertEqual(getattr(target, member), before)

    def test_a_wrong_argument_of_execute_leaves_the_former_ones_written(self):
        """Word les lit et les écrit dans l'ordre, jusqu'à celui qui est faux."""
        document = self.open()
        for name, value, code in (
            ("Wrap", "abc", 0x80020005),
            ("Wrap", None, 0x80020005),
            ("Wrap", 3, 0x800A1200),
            ("ReplaceWith", "x" * 256, 0x800A16DE),
        ):
            find = document.Content.Find
            with self.subTest(name, value=value):
                with self.assertFails(0x80020009, code):
                    execute_only(find, **{"FindText": "{{nom}}", "MatchCase": True, "ReplaceWith": "a", name: value})
                self.assertEqual((find.Text, find.MatchCase, find.Replacement.Text), ("{{nom}}", True, ""))
        self.assertEqual(self.replacements(document), [])

    def test_a_too_long_value_erases_the_former_one(self):
        """Word oublie la valeur précédente en refusant la nouvelle."""
        find = self.open().Content.Find
        for way, refuse in {
            "Replacement.Text": lambda: setattr(find.Replacement, "Text", "x" * 256),
            "Execute": lambda: execute_only(find, ReplaceWith="x" * 256),
        }.items():
            find.Replacement.Text = "Dupont"
            with self.subTest(way):
                with self.assertFails(0x80020009, 0x800A16DE):
                    refuse()
                self.assertEqual(find.Replacement.Text, "")


class SelectionTest(FolderTest):
    """La sélection, que l'application cliente ramène au début, puis fait avancer d'un repère à l'autre."""

    def setUp(self):
        super().setUp()
        self.word = self.start()
        self.document = self.word.Documents.Open(str(TEMPLATE), False, True)

    def orders(self):
        """Enregistre le document, et relève ce que le moteur a reçu entre l'ouverture et l'enregistrement."""
        output = self.folder / "ordres.docx"
        self.document.SaveAs2(str(output), WD_FORMAT_XML_DOCUMENT)
        return read_orders(output)[1:-1]

    def test_finds_a_text_one_place_after_the_other(self):
        """Le faux moteur trouve deux fois {{nom}}, et jamais {{absent}}."""
        for text, expected in (("{{nom}}", [True, True, False]), ("{{absent}}", [False])):
            with self.subTest(text):
                # Word répond par un nombre de caractères, que le service ne connaît pas.
                self.assertIsNone(self.word.Selection.HomeKey(Unit=WD_STORY))
                self.word.Selection.Find.Text = text
                self.assertEqual([self.word.Selection.Find.Execute() for _ in expected], expected)
                self.assertIs(self.word.Selection.Find.Found, False)
        self.assertIs(self.document.Saved, True)
        search = ["find", {"find": ANY_CASE, "wraps": False}]
        self.assertEqual(self.orders()[:5], [["home", None], search, search, search, ["home", None]])

    def test_types_in_place_of_every_text_found(self):
        """Comme une application qui remplit par la sélection. Comme dans Word, Found reste vrai après une saisie."""
        self.word.Selection.HomeKey(Unit=WD_STORY)
        self.word.Selection.Find.Text = "{{nom}}"
        while self.word.Selection.Find.Execute():
            self.assertIsNone(self.word.Selection.TypeText(Text="1, rue du Lac\n69000 Lyon"))
            self.assertIs(self.word.Selection.Find.Found, True)
        self.assertIs(self.document.Saved, False)
        search = ["find", {"find": ANY_CASE, "wraps": False}]
        value = ["type", {"paragraphs": ["1, rue du Lac", "69000 Lyon"]}]
        self.assertEqual(self.orders(), [["home", None], search, value, search, value, search])

    def test_types_a_number_of_python_as_a_text(self):
        """pywin32 le change en texte, car l'adaptateur COM décrit cet argument comme un texte, à l'image de Word."""
        for value in 12, 8.5, True, None:
            self.word.Selection.TypeText(Text=value)
        self.assertEqual([order["paragraphs"] for _, order in self.orders()], [["12"], ["8.5"], ["True"], ["None"]])

    def test_a_cut_neither_skips_a_place_nor_types_twice(self):
        """La demande repart avec le même numéro, et le proxy redonne sa réponse sans rien refaire."""
        self.add_relay(faults=itertools.cycle(("demande perdue", "réponse perdue", None)))
        word = self.start()
        self.document = word.Documents.Open(str(TEMPLATE), False, True)
        word.Selection.HomeKey(WD_STORY)
        word.Selection.Find.Text = "{{nom}}"
        while word.Selection.Find.Execute():
            word.Selection.TypeText("Dupont")
        self.assertEqual([action for action, _ in self.orders()], ["home", *("find", "type") * 2, "find"])

    def test_starts_again_at_the_beginning_only_when_asked(self):
        """Comme Word, qui remet Wrap à 0 après une recherche depuis le début du document."""
        find = self.word.Selection.Find
        find.Text, find.Wrap = "{{nom}}", WD_FIND_CONTINUE
        self.assertIs(find.Execute(), True)
        self.assertEqual(find.Wrap, WD_FIND_STOP)
        self.assertIs(find.Execute(), True)
        self.assertEqual([order["wraps"] for _, order in self.orders()], [True, False])

    def test_replacing_nothing_is_a_search(self):
        """Word ne se sert alors pas de ReplaceWith. VBScript envoie un entier court."""
        find = self.word.Selection.Find
        for nothing in (WD_REPLACE_NONE, win32com.client.VARIANT(pythoncom.VT_I2, WD_REPLACE_NONE)):
            self.assertIs(execute_only(find, FindText="{{nom}}", ReplaceWith="Dupont", Replace=nothing), True)
        self.assertEqual(find.Replacement.Text, "Dupont")
        self.assertEqual([action for action, _ in self.orders()], ["find", "find"])

    def test_refuses_to_replace_only_the_next_text(self):
        """Word le fait avec Replace=1, qui est aussi la valeur de Replace omis quand ReplaceWith est donné."""
        find = self.word.Selection.Find
        for arguments in ({"ReplaceWith": "Dupont", "Replace": WD_REPLACE_ONE}, {"ReplaceWith": "Dupont"}):
            with self.subTest(arguments), self.assertFails(0x80020009, 0x80004001):
                execute_only(find, FindText="{{nom}}", **arguments)
        self.assertEqual(self.orders(), [])

    def test_only_the_selection_searches_without_replacing(self):
        """Depuis une plage, cette recherche n'a pas été comparée à Word."""
        for area in (self.document.Content, self.document.Range()):
            with self.assertFails(0x80020009, 0x80004001):
                execute_only(area.Find, FindText="{{nom}}")
        self.assertEqual(self.orders(), [])

    def test_says_when_a_replacement_starts_from_the_selection(self):
        """Le service le refuse alors si elle n'est pas au début du document."""
        for place in (self.word.Selection, self.document.Content):
            options = {"FindText": "{{nom}}", "ReplaceWith": "Dupont", "Replace": WD_REPLACE_ALL}
            self.assertIs(execute_only(place.Find, **options), True)
        self.assertEqual([order["from_selection"] for _, order in self.orders()], [True, False])

    def test_a_failure_of_the_engine_closes_the_document(self):
        with self.assertFails(0x80020009, 0x80004005):
            execute_only(self.word.Selection.Find, FindText="{{panne}}")
        self.assertEqual(self.word.Documents.Count, 0)

    def test_refuses_any_other_gesture(self):
        """Le journal nomme chacun, sans le texte à écrire."""
        start = len(read_journal())
        members = "TypeParagraph", "EndKey", "MoveRight", "Delete", "Paste", "Text", "Start", "Range"
        for member in members:
            with self.subTest(member), self.assertRaises(AttributeError):
                getattr(self.word.Selection, member)
        # Au début de la ligne, puis en étendant la sélection.
        for arguments in ((), (5,), (WD_STORY, 1)):
            with self.subTest(arguments), self.assertFails(0x80020009, 0x80004001):
                self.word.Selection.HomeKey(*arguments)
        lines = [line for line in read_journal()[start:] if line["result"] != "ok"]
        self.assertEqual({line["object"] for line in lines}, {"Selection"})
        self.assertEqual(
            [(line["member"], line["result"]) for line in lines],
            [(member, "0x80020006") for member in members] + [("HomeKey", "0x80004001")] * 3,
        )


class OpenTest(FolderTest):
    """Les arguments et les fichiers que reçoit Documents.Open."""

    def setUp(self):
        super().setUp()
        self.template = Path(shutil.copy(TEMPLATE, self.folder / "Modèle.docx"))

    def test_accepts_the_options_compared_to_word(self):
        documents = self.start().Documents
        for number, (name, values) in enumerate(OPEN.items()):
            for value in values:
                with self.subTest(name, value=value):
                    documents.Open(str(self.template), *[OMITTED] * number, value).Close(0)

    def test_refuses_the_options_never_compared_to_word(self):
        with SERVICE.operations() as operations:
            word = self.start()
            for name, value in (
                ("ConfirmConversions", True),
                ("ReadOnly", 5),
                ("ReadOnly", "False"),
                ("ReadOnly", 1.0),
                ("PasswordDocument", "secret"),
                ("Revert", -1),
                ("Format", 1),
                ("Format", False),
                ("Encoding", 65001),
                ("OpenAndRepair", True),
                ("XMLTransform", None),
            ):
                options = dict.fromkeys(OPEN, OMITTED) | {name: value}
                with self.subTest(name, value=value), self.assertFails(0x80020009, 0x80004001):
                    word.Documents.Open(str(self.template), *options.values())
            word.Quit(0)
        self.assertEqual([one["operation"] for one in operations], ["create", "quit"])

    def test_a_file_already_open_gives_the_same_document(self):
        documents = self.start().Documents
        first = documents.Open(str(self.template), False, True)
        replace(first, "{{nom}}", "Dupont")
        other_name = str(self.template).upper().replace("\\", "/")
        second = documents.Open(other_name, False, False)
        self.assertEqual(second._oleobj_, first._oleobj_)
        self.assertEqual([value for _, value in self.replacements(second)], ["Dupont"])

    def test_a_document_gives_its_application(self):
        word = self.start()
        for document in (word.Documents.Open(str(self.template)), word.Documents.Add(str(TEMPLATE))):
            with self.subTest(document.Name):
                self.assertEqual(document.Application._oleobj_, word._oleobj_)

    def test_gives_a_new_document_once_the_former_is_closed(self):
        for closing in ("Close", "Revert"):
            with self.subTest(closing):
                documents = self.start().Documents
                first = documents.Open(str(self.template), False, True)
                replace(first, "{{nom}}", "Dupont")
                if closing == "Close":
                    first.Close(0)
                second = documents.Open(str(self.template), *[OMITTED] * 5, closing == "Revert")
                self.assertNotEqual(second._oleobj_, first._oleobj_)
                with self.assertFails(0x80010108):
                    first.Content  # noqa: B018
                self.assertEqual(self.replacements(second), [])

    def test_gives_a_new_document_after_the_engine_failed(self):
        """L'application cliente peut ainsi passer au patient suivant."""
        documents = self.start().Documents
        first = documents.Open(str(self.template), False, True)
        with self.assertFails(0x80020009, 0x80004005):
            replace(first, "{{panne}}", "Dupont")
        with self.assertFails(0x80010108):
            first.Content  # noqa: B018
        second = documents.Open(str(self.template), False, True)
        self.assertIs(replace(second, "{{nom}}", "Dupont"), True)

    def test_keeps_a_document_that_the_proxy_still_has(self):
        """Après une erreur imprévue du proxy, qui a pourtant le code d'une panne du moteur."""
        document = self.open()
        with self.assertFails(0x80020009, 0x80004005):
            replace(document, "{{erreur}}", "Dupont")
        self.assertIs(replace(document, "{{nom}}", "Dupont"), True)

    def test_a_relative_name_starts_from_the_documents_folder(self):
        documents = self.start().Documents
        folder = Path(self.enterContext(tempfile.TemporaryDirectory(dir=WINDOWS_DOCUMENTS)))
        expected = documents.Open(str(shutil.copy(TEMPLATE, folder / "a.docx")), False, True)
        for name in (rf"{folder.name}\a.docx", rf".\{folder.name}\a.docx", f"{folder.name}/a.docx"):
            with self.subTest(name):
                self.assertEqual(documents.Open(name, False, True)._oleobj_, expected._oleobj_)
        expected.SaveAs2(rf"{folder.name}\b", WD_FORMAT_XML_DOCUMENT)
        self.assertTrue((folder / "b.docx").exists())

    def test_opens_a_template_that_someone_edits(self):
        with self.template.open("r+b"):
            self.assertIs(replace(self.open(self.template), "{{nom}}", "Dupont"), True)

    def test_refuses_a_wrong_file_like_word(self):
        documents = self.start().Documents
        damaged, forbidden = self.folder / "abîmé.docx", shutil.copy(TEMPLATE, self.folder / "interdit.docx")
        damaged.write_text("Ce n'est pas un DOCX.")
        # Lecture interdite à tous les comptes. L'effacement reste permis.
        run("icacls", forbidden, "/deny", "*S-1-1-0:(RD)")
        locked = shutil.copy(TEMPLATE, self.folder / "verrouillé.docx")
        lock = win32file.CreateFile(str(locked), win32con.GENERIC_READ, 0, None, win32con.OPEN_EXISTING, 0, None)
        self.addCleanup(lock.Close)
        self.enterContext(network_drive(Path(self.folder.anchor)))
        for file, code, shared_code in (
            (self.folder / "absent.docx", 0x800A1436, 0x800A1066),
            (self.folder / "absent" / "a.docx", 0x800A1436, 0x800A1066),
            (self.template.with_suffix(""), 0x800A1436, 0x800A1066),
            (self.folder, 0x800A154F, 0x800A1436),
            (locked, 0x800A1551, 0x800A1066),
            (forbidden, 0x800A17AA, 0x800A1066),
            (damaged, 0x800A1401, 0x800A1401),
        ):
            names = {str(file): code, through_network(file): shared_code, through_drive(file): shared_code}
            for name, expected in names.items():
                with self.subTest(name, code=f"0x{expected:X}"), self.assertFails(0x80020009, expected):
                    documents.Open(name, False, True)

    def test_refuses_a_name_that_word_reads_its_own_way(self):
        documents = self.start().Documents
        root, rest = self.template.drive, str(self.template)[2:]
        unusual = (f'"{self.template}"', self.template.as_uri(), rf"{self.folder}\*.docx", rf"{self.folder}\.docx")
        for name in (rest, root + rest[1:], *unusual):
            with self.subTest(name), self.assertFails(0x80020009, 0x80004001):
                documents.Open(name, False, True)

    def test_answers_like_word_without_a_file_name(self):
        documents = self.start().Documents
        self.assertIsNone(documents.Open(""))
        for arguments, code in (((), 0x8002000F), ((12,), 0x80020005), ((None,), 0x80020005)):
            with self.subTest(arguments), self.assertFails(code):
                documents.Open(*arguments)


class AddTest(FolderTest):
    """Des documents créés par Documents.Add, au-delà des questions d'AnswersTest."""

    def setUp(self):
        super().setUp()
        self.template = self.folder / "modèle.dotx"
        self.template.write_bytes(as_kind(TEMPLATE.read_bytes(), "dotx"))
        self.word = self.start()
        self.documents = self.word.Documents

    def test_two_documents_of_a_template_do_not_mix(self):
        first, second = self.documents.Add(str(self.template)), self.documents.Add(str(self.template))
        self.assertEqual([first.Name, second.Name], ["Document1", "Document2"])
        documents = {"Dupont": first, "Martin": second}
        for value, document in documents.items():
            replace(document, "{{nom}}", value)
        for value, document in documents.items():
            output = self.folder / f"{value}.docx"
            document.SaveAs2(str(output), WD_FORMAT_XML_DOCUMENT)
            self.assertEqual(read_replacements(output), [(list("{{nom}}"), value)])

    def test_never_chooses_where_to_save(self):
        """Word n'a pas été interrogé : il pourrait écrire dans le dossier de son utilisateur."""
        document = self.documents.Add(str(self.template))
        with SERVICE.operations() as operations:
            for save in (
                document.Save,
                document.SaveAs2,
                lambda: document.SaveAs2(OMITTED, WD_FORMAT_XML_DOCUMENT),
                lambda: document.SaveAs2(OMITTED, WD_FORMAT_PDF),
            ):
                with self.subTest(save), self.assertFails(0x80020009, 0x80004001):
                    save()
            self.word.Quit(0)
        self.assertEqual([one["operation"] for one in operations], ["quit"])
        self.assertEqual(list(self.folder.iterdir()), [self.template])

    def test_opens_a_template_once_its_documents_are_closed(self):
        document = self.documents.Add(str(self.template))
        with self.assertFails(0x80020009, 0x80004001):
            self.documents.Open(str(self.template), False, True)
        document.Close(0)
        self.assertEqual(self.documents.Open(str(self.template), False, True).Name, self.template.name)


class SaveTest(FolderTest):
    """Les noms donnés à SaveAs2 et à ExportAsFixedFormat, et le fichier que le document garde ensuite."""

    def setUp(self):
        super().setUp()
        self.template = Path(shutil.copy(TEMPLATE, self.folder / "modèle.docx"))
        self.documents = self.start().Documents
        self.document = self.documents.Open(str(self.template), False, True)

    def test_adds_the_extension_only_to_a_name_without_a_point(self):
        for save, file_format, extension in (
            (self.document.SaveAs2, WD_FORMAT_XML_DOCUMENT, ".docx"),
            (self.document.SaveAs2, WD_FORMAT_PDF, ".pdf"),
            (self.document.ExportAsFixedFormat, WD_EXPORT_FORMAT_PDF, ".pdf"),
        ):
            for name, written in (
                ("nom", f"nom{extension}"),
                ("nom ", f"nom {extension}"),
                ("nom.", "nom"),
                ("nom.prenom", "nom.prenom"),
                ("nom..docx", "nom..docx"),
                ("nom.docx ", "nom.docx"),
                (" nom.docx", " nom.docx"),
            ):
                with self.subTest(name, extension=extension), tempfile.TemporaryDirectory(dir=self.folder) as folder:
                    save(f"{folder}/{name}", file_format)
                    self.assertEqual(os.listdir(folder), [written])

    def test_refuses_a_wrong_output_like_word(self):
        """Aucun fichier ne change, et le document reste utilisable."""
        read_only, locked, other = (self.folder / name for name in ("protégé.docx", "occupé.docx", "autre.docx"))
        for file in (read_only, locked, other):
            shutil.copy(TEMPLATE, file)
        read_only.chmod(stat.S_IREAD)
        self.documents.Open(str(other), False, True)
        files = read_files(self.folder)
        absent = self.folder / "absent" / "a.docx"
        forbidden = Path(self.enterContext(tempfile.TemporaryDirectory()))
        # Création de fichiers interdite à tous les comptes.
        run("icacls", forbidden, "/deny", "*S-1-1-0:(WD)")
        with locked.open("rb"):
            for file, code in (
                (absent, 0x800A1420),
                (self.folder / "a?.docx", 0x800A1420),
                # Ce qu'écrirait une application cliente pour un patient sans nom.
                (self.folder / ".docx", 0x800A1420),
                (f"{self.folder}\\", 0x800A1420),
                ("", 0x800A1420),
                (other, 0x800A1421),
                (self.template, 0x800A1423),
                (read_only, 0x800A1423),
                (forbidden / "a.docx", 0x800A1424),
                (locked, 0x800A14E9),
                (through_network(absent), 0x800A1420),
                (through_network(other), 0x800A1551),
                (through_network(self.template), 0x800A1551),
                (through_network(read_only), 0x800A1771),
                (through_network(forbidden / "a.docx"), 0x800A1771),
                (through_network(locked), 0x800A1551),
            ):
                for save, file_format, expected in (
                    (self.document.SaveAs2, WD_FORMAT_XML_DOCUMENT, code),
                    (self.document.SaveAs2, WD_FORMAT_PDF, 0x800A1066),
                    (self.document.ExportAsFixedFormat, WD_EXPORT_FORMAT_PDF, 0x80004005),
                ):
                    with self.subTest(file=file, code=f"0x{expected:X}"), self.assertFails(0x80020009, expected):
                        save(str(file), file_format)
        self.assertEqual(read_files(self.folder), files)
        self.assertEqual(list(forbidden.iterdir()), [])
        self.document.SaveAs2(str(locked), WD_FORMAT_XML_DOCUMENT)
        self.assertNotEqual(locked.read_bytes(), files[locked.name])

    def test_a_docx_becomes_the_open_file_but_a_pdf_does_not(self):
        pdf, docx = str(self.folder / "a.pdf"), str(self.folder / "a.docx")
        self.document.SaveAs2(pdf, WD_FORMAT_PDF)
        self.document.ExportAsFixedFormat(pdf, WD_EXPORT_FORMAT_PDF)
        self.assertEqual(self.documents.Open(str(self.template), False, True)._oleobj_, self.document._oleobj_)
        self.document.SaveAs2(docx, WD_FORMAT_XML_DOCUMENT)
        self.assertEqual(self.documents.Open(docx, False, True)._oleobj_, self.document._oleobj_)
        self.assertNotEqual(self.documents.Open(str(self.template), False, True)._oleobj_, self.document._oleobj_)

    def test_the_default_format_of_word_gives_the_same_docx(self):
        """Lui aussi devient ensuite le fichier ouvert."""
        replace(self.document, "{{nom}}", "Dupont")
        first, second = self.folder / "a.docx", self.folder / "b.docx"
        self.document.SaveAs2(str(first), WD_FORMAT_XML_DOCUMENT)
        self.document.SaveAs2(str(self.folder / "b"), WD_FORMAT_DOCUMENT_DEFAULT)
        self.assertEqual(second.read_bytes(), first.read_bytes())
        self.assertEqual(self.documents.Open(str(second), False, True)._oleobj_, self.document._oleobj_)

    def test_save_as_gives_the_documents_of_save_as2(self):
        """`SaveAs` est appelé comme le fait docx2pdf : le format est nommé, les autres arguments sont omis."""
        replace(self.document, "{{nom}}", "Dupont")
        for file_format, extension in ((WD_FORMAT_XML_DOCUMENT, "docx"), (WD_FORMAT_PDF, "pdf")):
            save_as_path, save_as2_path = (self.folder / f"{name}.{extension}" for name in ("a", "b"))
            self.document.SaveAs(str(save_as_path), FileFormat=file_format)
            self.document.SaveAs2(str(save_as2_path), FileFormat=file_format)
            with self.subTest(extension):
                self.assertEqual(save_as_path.read_bytes(), save_as2_path.read_bytes())

    def test_saves_in_the_open_file_without_a_name(self):
        with self.assertFails(0x80020009, 0x800A1423):
            self.document.SaveAs2()
        # Le nouveau fichier n'est plus en lecture seule. Lui aussi garde un nom sans extension.
        self.document.SaveAs2(str(self.folder / "a."), WD_FORMAT_XML_DOCUMENT)
        replace(self.document, "{{nom}}", "Dupont")
        self.document.SaveAs2()
        self.assertEqual([value for _, value in read_replacements(self.folder / "a")], ["Dupont"])
        with self.assertFails(0x80020009, 0x800A1066):
            self.document.SaveAs2(OMITTED, WD_FORMAT_PDF)
        self.assertEqual({file.name for file in self.folder.iterdir()}, {"modèle.docx", "a"})

        editable = self.documents.Open(str(self.template), False, False)
        replace(editable, "{{nom}}", "Martin")
        editable.SaveAs2()
        self.assertEqual([value for _, value in read_replacements(self.template)], ["Martin"])

    def test_converts_the_arguments_of_export_like_word(self):
        """Les deux premiers ont un type imposé, contrairement à ceux des autres méthodes."""
        output, document = self.folder / "a.pdf", self.document._oleobj_
        for arguments in (("17",), (17.4,), (17, OMITTED), (17, "False")):
            with self.subTest(arguments):
                document.Invoke(EXPORT, 0, METHOD, False, str(output), *arguments)
                output.unlink()
        for arguments, code in (
            ((), 0x8002000E),
            ((str(output),), 0x8002000E),
            ((str(output), OMITTED), 0x8002000F),
            ((str(output), "abc"), 0x80020005),
            ((str(output), None), 0x80020005),
            ((str(output), 2**40), 0x8002000A),
            ((str(output), 17, "abc"), 0x80020005),
        ):
            with self.subTest(arguments), self.assertFails(code):
                document.Invoke(EXPORT, 0, METHOD, False, *arguments)
        self.assertFalse(output.exists())

    def test_takes_a_number_as_a_name_only_to_export(self):
        # Tiré au hasard, car le fichier est écrit dans « Documents ».
        number = 10**9 + secrets.randbelow(10**9)
        output = WINDOWS_DOCUMENTS / f"{number}.pdf"
        self.addCleanup(output.unlink, missing_ok=True)
        for file_format in (WD_FORMAT_XML_DOCUMENT, WD_FORMAT_PDF):
            with self.subTest(file_format), self.assertFails(0x80020005):
                self.document.SaveAs2(number, file_format)
        self.assertFalse(output.exists())
        self.document._oleobj_.Invoke(EXPORT, 0, METHOD, False, number, WD_EXPORT_FORMAT_PDF)
        self.assertTrue(output.exists())

    def test_notes_a_docx_written_under_a_name_in_doc(self):
        """C'est ce que Word écrit quand aucun format n'est demandé. Le journal ne donne pas le nom du fichier."""
        docx = self.folder / "a.docx"
        self.document.SaveAs2(str(docx))
        self.assertNotIn("message", read_journal()[-1])
        for method, name, *file_format in (
            ("SaveAs", "Dupont.doc"),
            ("SaveAs2", "MARTIN.DOC"),
            ("SaveAs2", "Martin2.doc", WD_FORMAT_DOCUMENT_DEFAULT),
        ):
            save, output = getattr(self.document, method), self.folder / name
            with self.subTest(method, file_format=file_format):
                with self.assertFails(0x80020009, 0x80004001):
                    save(str(output), WD_FORMAT_DOCUMENT)
                self.assertFalse(output.exists())
                save(str(output), *file_format)
                line = read_journal()[-1]
                self.assertEqual((line["member"], line["result"]), (method, "ok"))
                self.assertIn("DOCX", line["message"])
                self.assertEqual(output.read_bytes(), docx.read_bytes())
                self.assertEqual(self.document.Name, name)
        self.assertNotRegex(JOURNAL.read_text(encoding="utf-8"), "(?i)dupont|martin")


class PrintTest(FolderTest):
    """L'impression, vers une imprimante par défaut qui écrit dans un fichier.

    Elle reste en pause, et garde les travaux dans sa file : deux travaux à la suite se disputeraient ce fichier. Seul
    `read_paper` la relance.
    """

    maxDiff = None

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        folder = Path(cls.enterClassContext(tempfile.TemporaryDirectory())).resolve()
        cls.paper = folder / f"{PRINTER}.pdf"
        try:
            former = win32print.GetDefaultPrinter()
        except RuntimeError:
            # Les machines de GitHub n'ont pas d'imprimante par défaut.
            former = None
        cls.addClassCleanup(run_script, "System32", "ps1", REMOVE_PRINTERS, folder, PRINTER, OTHER_PRINTER)
        run_script("System32", "ps1", ADD_PRINTERS, folder, PRINTER, OTHER_PRINTER)
        cls.enterClassContext(lasting_default_printer())
        if former:
            cls.addClassCleanup(win32print.SetDefaultPrinter, former)
        win32print.SetDefaultPrinter(PRINTER)

    def setUp(self):
        super().setUp()
        self.printer, self.other_printer = map(self.open_printer, (PRINTER, OTHER_PRINTER))

    def open_printer(self, name):
        """Met une imprimante en pause. Sa file sera vidée à la fin du test."""
        printer = win32print.OpenPrinter(name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
        self.addCleanup(win32print.ClosePrinter, printer)
        self.addCleanup(self.empty_queue, printer)
        self.control(win32print.PRINTER_CONTROL_PAUSE, printer)
        return printer

    def control(self, command, printer=None):
        win32print.SetPrinter(printer or self.printer, 0, None, command)

    def set_port(self, port):
        description = win32print.GetPrinter(self.printer, 2) | {"pPortName": str(port), "pSecurityDescriptor": None}
        win32print.SetPrinter(self.printer, 2, description, 0)

    @staticmethod
    def choose(printer, **settings):
        """Change des réglages de l'imprimante, comme l'utilisateur dans Windows, pour ce compte seulement."""
        flags = {
            "PaperSize": win32con.DM_PAPERSIZE,
            "Duplex": win32con.DM_DUPLEX,
            "Color": win32con.DM_COLOR,
            "DefaultSource": win32con.DM_DEFAULTSOURCE,
        }
        chosen = win32print.GetPrinter(printer, 2)["pDevMode"]
        for name, value in settings.items():
            chosen.Fields |= flags[name]
            setattr(chosen, name, value)
        win32print.SetPrinter(printer, 9, {"pDevMode": chosen}, 0)

    def jobs(self, printer=None):
        """Les travaux dans la file d'attente de l'imprimante, y compris ceux qui sont finis."""
        return win32print.EnumJobs(printer or self.printer, 0, 100, 1)

    def empty_queue(self, printer):
        self.control(win32print.PRINTER_CONTROL_PURGE, printer)
        self.assertTrue(wait_until(lambda: not self.jobs(printer)), self.jobs(printer))

    def read_paper(self):
        """Laisse l'imprimante écrire le travail de sa file, et renvoie ses pages, dessinées par Windows."""
        paper = self.folder / "papier.pdf"
        paper.unlink(missing_ok=True)

        def take():
            # Refusé tant que Windows écrit dans ce fichier.
            with contextlib.suppress(OSError):
                self.paper.replace(paper)
            return paper.exists()

        self.control(win32print.PRINTER_CONTROL_RESUME)
        self.assertTrue(wait_until(take, 30), f"rien d'imprimé : {self.jobs()}")
        self.control(win32print.PRINTER_CONTROL_PAUSE)
        return draw_with_windows(paper.read_bytes())

    def open_rendered_as(self, pdf, name="modèle.docx"):
        """Ouvre un document dont le faux moteur donne ce PDF à imprimer."""
        template = self.folder / name
        shutil.copy(TEMPLATE, template)
        with zipfile.ZipFile(template, "a") as archive:
            archive.writestr("rendu.pdf", pdf)
        return self.open(template)

    def test_prints_the_pages_of_the_pdf(self):
        """Dans l'ordre, chacune dans son sens, avec les mêmes mots aux mêmes places et les mêmes polices."""
        pdf = (RENDERED / "cinq-pages.pdf").read_bytes()
        self.open_rendered_as(pdf).PrintOut()
        expected = [reduce(image) for image in draw_with_windows(pdf)]
        self.assertLess(largest_difference(self.read_paper(), expected), TOLERANCE)

    def test_prints_the_copies_in_the_order_asked(self):
        """Un exemplaire après l'autre, ou chaque page deux fois : l'imprimante d'essai ne saurait pas le faire."""
        pdf = (RENDERED / "cinq-pages.pdf").read_bytes()
        document = self.open_rendered_as(pdf)
        pages = [reduce(image) for image in draw_with_windows(pdf)]
        for collate, expected in ((True, [*pages, *pages]), (False, [page for page in pages for _ in range(2)])):
            with self.subTest(collate=collate):
                print_only(document, Copies=2, Collate=collate)
                self.assertLess(largest_difference(self.read_paper(), expected), TOLERANCE)

    def test_prints_the_chosen_pages(self):
        """Dans l'ordre demandé, et autant de fois qu'elles sont demandées."""
        pdf = (RENDERED / "cinq-pages.pdf").read_bytes()
        document = self.open_rendered_as(pdf)
        pages = [reduce(image) for image in draw_with_windows(pdf)]
        choices = (
            ((document,), {"Range": 3, "From": "2", "To": "3"}, [2, 3]),
            ((document,), {"Range": 4, "Pages": "5-4,1,1"}, [5, 4, 1, 1]),
            ((document,), {"PageType": 2, "Copies": 2, "Collate": True}, [2, 4, 2, 4]),
            ((document.Application, PRINT_ACTIVE), {"Range": 4, "Pages": "2", "Copies": 2}, [2, 2]),
        )
        for target, arguments, numbers in choices:
            with self.subTest(arguments):
                print_only(*target, **arguments)
                expected = [pages[number - 1] for number in numbers]
                self.assertLess(largest_difference(self.read_paper(), expected), TOLERANCE)

    def test_prints_on_the_chosen_printer(self):
        """Pour cette session seulement. L'imprimante par défaut de Windows reste la même."""
        word = self.start()
        document = word.Documents.Open(str(TEMPLATE))
        with_port = f"{OTHER_PRINTER} on {win32print.GetPrinter(self.other_printer, 2)['pPortName']}"
        for chosen, printed in ((OTHER_PRINTER.lower(), (0, 1)), (with_port, (0, 2)), ("", (1, 2))):
            with self.subTest(chosen):
                word.ActivePrinter = chosen
                document.PrintOut()
                self.assertEqual((len(self.jobs()), len(self.jobs(self.other_printer))), printed)
                self.assertEqual(win32print.GetDefaultPrinter(), PRINTER)
                self.assertEqual(self.start().ActivePrinter, PRINTER)

    def test_never_notes_the_name_of_a_printer(self):
        start, word = len(read_journal()), self.start()
        word.ActivePrinter = OTHER_PRINTER
        word.Documents.Open(str(TEMPLATE)).PrintOut()
        with self.assertFails(0x80020009, 0x800A1460):
            word.ActivePrinter = "Bureau de Dupont"
        self.assertNotRegex(json.dumps(read_journal()[start:]), f"{OTHER_PRINTER}|Dupont")

    def test_prints_the_active_document_like_a_recorded_macro(self):
        first, last = (shutil.copy(TEMPLATE, self.folder / name) for name in ("actif.docx", "autre.docx"))
        run_script("System32", "ps1", PRINT_LIKE_A_MACRO, first, last)
        self.assertEqual([job["pDocument"] for job in self.jobs()], ["actif.docx"])

    def test_never_prints_without_an_active_document(self):
        """Un document caché ne le devient pas. Word n'a été interrogé que sans aucun document."""
        word = self.start()
        word.Documents.Open(str(TEMPLATE), *[OMITTED] * 10, False)
        with self.assertFails(0x80020009, 0x800A11FD):
            word.PrintOut()
        self.assertEqual(self.jobs(), ())

    def test_keeps_the_only_option_it_knows(self):
        """Elle ne change rien à l'attente. Le journal nomme les autres."""
        word = self.start()
        word.Options.PrintBackground = False
        self.assertIs(word.Options.PrintBackground, False)
        with self.assertRaises(AttributeError):
            _ = word.Options.PrintDraft
        line = read_journal()[-1]
        self.assertEqual([line[name] for name in ("object", "member")], ["Options", "PrintDraft"])

    def test_changes_neither_the_document_nor_saved(self):
        document = self.open()
        document.PrintOut()
        self.assertTrue(document.Saved)
        replace(document, "{{nom}}", "Dupont")
        document.PrintOut()
        self.assertFalse(document.Saved)
        self.assertEqual([value for _, value in self.replacements(document)], ["Dupont"])

    def test_answers_like_word_or_refuses(self):
        ours, word = self.ask("printing_answers.py", with_seen=True)
        self.assertEqual(ours.keys(), word.keys())
        pages_in_word = {case: sum(count for _, count in answer.pop("seen", ())) for case, answer in word.items()}
        # L'imprimante est en pause : ses travaux attendent, dans l'ordre des questions.
        printed = [case for case, answer in ours.items() if answer == {"result": None}]
        pages = dict(zip(printed, (job["TotalPages"] for job in self.jobs()), strict=True))
        # Avec plusieurs exemplaires, Word peut laisser l'imprimante faire les autres.
        compared = [case for case in printed if not re.search("Copies='?2", case)]
        self.assertGreater(len(compared), 25)
        self.assertEqual({case: pages[case] for case in compared}, {case: pages_in_word[case] for case in compared})
        # Quand toutes les pages demandées sont après la fin, Word n'imprime rien et ne le dit pas.
        after_the_end = ("Range=3, From='8', To='9'", "Range=4, Pages='9'")
        no_page = {"hresult": "0x80020009", "scode": "0x800A1415"}
        # Refusés : la sélection, la page courante, les documents qui ne numérotent pas leurs pages de 1 à n, et les
        # valeurs que Word convertit ou ne connaît pas.
        self.assertUnlike(ours, word, {f"Contrat d'essai.docx, {choice}": no_page for choice in after_the_end}, 21)

    def test_names_the_refused_argument_in_the_journal(self):
        """Dans un fichier, plusieurs pages par feuille, recto verso manuel, commentaires seuls."""
        document = self.open()
        to_file = {"PrintToFile": True, "OutputFileName": "a.pdf"}
        for name, value in {**to_file, "PrintZoomColumn": 2, "ManualDuplexPrint": True, "Item": 2}.items():
            with self.subTest(name), self.assertFails(0x80020009, 0x80004001):
                print_only(document, **{name: value})
            self.assertIn(name, read_journal()[-1]["message"])
        # Lu comme une propriété, il a l'erreur de toute méthode.
        with self.assertFails(0x80020009, 0x800A16E6):
            document._oleobj_.Invoke(PRINT_OUT, 0, READ, True)
        self.assertEqual(self.jobs(), ())

    def test_never_sends_the_name_of_a_file_or_of_a_printer(self):
        """Même pour le faire refuser par le proxy."""
        relay = self.add_relay()
        word = self.open().Application
        for name in ("OutputFileName", "ActivePrinterMacGX", "FileName"):
            with self.subTest(name):
                with self.assertFails(0x80020009, 0x80004001):
                    print_only(word, PRINT_ACTIVE, **{name: "Dupont"})
                self.assertIn(name, read_journal()[-1]["message"])
        self.assertNotIn(b"Dupont", b"".join(relay.requests))

    def test_shows_the_name_of_the_document_in_the_queue(self):
        """Comme Word. L'application reprend la main même si l'imprimante est en pause."""
        letter = shutil.copy(TEMPLATE, self.folder / "Lettre à Zoé.docx")
        documents = self.start().Documents
        documents.Open(str(letter)).PrintOut()
        new = documents.Add(str(TEMPLATE))
        new.PrintOut()
        # Un nouveau document perd son nom si son PDF est enregistré avant lui.
        new.ExportAsFixedFormat(str(self.folder / "a.pdf"), WD_EXPORT_FORMAT_PDF)
        new.PrintOut()
        self.assertEqual([job["pDocument"] for job in self.jobs()], ["Lettre à Zoé.docx", "Document1", "Document"])

    def test_notes_the_number_of_pages_and_of_copies(self):
        """Mais ni le nom du document, ni celui de l'imprimante."""
        start = len(read_journal())
        document = self.open_rendered_as((RENDERED / "cinq-pages.pdf").read_bytes(), "confidentiel.docx")
        print_only(document, Range=4, Pages="1,3-", Copies=3)
        line = read_journal()[-1]
        self.assertEqual(
            [line[name] for name in ("object", "member", "result", "pages", "copies")],
            ["Document", "PrintOut", "ok", 4, 3],
        )
        self.assertNotRegex(json.dumps(read_journal()[start:]), f"confidentiel|{PRINTER}")

    def test_puts_each_page_on_its_sheet_like_word(self):
        """Relevé dans Word le 29 décembre 2026, en points, avec une imprimante réglée en A4 puis au format Lettre."""
        mark = 42.48, 42.40
        cases = {
            win32con.DMPAPER_A4: (
                # La page, sa feuille, puis la place et le côté de la marque.
                ((595.3, 841.9), 595, 842, *mark, 72),
                ((841.9, 595.3), 842, 595, *mark, 72),
                ((419.5, 595.3), 420, 595, *mark, 72),
                ((841.9, 1190.6), 842, 1191, *mark, 72),
                # Une page de 150 mm, sur une feuille de 148 mm.
                ((283.5, 425.2), 283, 420, *mark, 72),
                ((425.2, 283.5), 420, 283, *mark, 72),
                # Au format américain Lettre, elle est réduite à l'A4 et placée au milieu.
                ((612, 792), 595, 842, 41.40, 76.98, 70),
                ((792, 612), 842, 595, 77.16, 41.22, 70),
                # L'imprimante n'a pas de feuille de ce format : la page garde sa taille, en haut et au milieu.
                ((340.2, 340.2), 595, 842, 170.04, 42.40, 72),
                ((581.1, 822.0), 595, 842, 49.56, 42.40, 72),
                # En largeur, le haut de la feuille est à droite de la page.
                ((822.0, 581.1), 842, 595, 62.40, 49.48, 72),
            ),
            win32con.DMPAPER_LETTER: (
                ((612, 792), 612, 792, *mark, 72),
                ((419.5, 595.3), 420, 595, *mark, 72),
                ((595.3, 841.9), 612, 792, 65.88, 39.84, 68),
            ),
        }
        self.addCleanup(self.choose, self.printer, PaperSize=win32con.DMPAPER_A4)
        for paper, expected_sheets in cases.items():
            self.choose(self.printer, PaperSize=paper)
            self.open_rendered_as(blank_pages(*[page for page, *_ in expected_sheets], mark=mark)).PrintOut()
            for (page, *expected), image in zip(expected_sheets, self.read_paper(), strict=True):
                with self.subTest(page, paper=paper):
                    measures = read_sheet(image)
                    self.assertLess(max(abs(a - b) for a, b in zip(measures, expected)), 1.5, (measures, expected))

    def test_follows_the_settings_of_the_printer(self):
        """Le recto verso, la couleur et le bac choisis dans Windows restent, même si l'A5 remplace le papier choisi."""
        network = self.enterContext(IppPrinter())
        self.addCleanup(run_script, "System32", "ps1", REMOVE_NETWORK_PRINTER, NETWORK_PRINTER)
        run_script("System32", "ps1", ADD_NETWORK_PRINTER, NETWORK_PRINTER, network.address)
        printer = win32print.OpenPrinter(NETWORK_PRINTER, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
        self.addCleanup(win32print.ClosePrinter, printer)
        port = win32print.GetPrinter(printer, 2)["pPortName"]
        # Le choix automatique, puis les deux bacs.
        _, first, second = win32print.DeviceCapabilities(NETWORK_PRINTER, port, win32con.DC_BINS)
        document = self.open_rendered_as(blank_pages((420, 595), A4))
        document.Application.ActivePrinter = NETWORK_PRINTER
        cases = (
            (win32con.DMDUP_VERTICAL, win32con.DMCOLOR_MONOCHROME, second),
            (win32con.DMDUP_SIMPLEX, win32con.DMCOLOR_COLOR, first),
        )
        for duplex, color, tray in cases:
            self.choose(printer, Duplex=duplex, Color=color, DefaultSource=tray)
            document.PrintOut()
        self.assertTrue(wait_until(lambda: len(network.jobs) == 2 and network.jobs[-1]["document"], 30), network.jobs)
        a5 = {"x-dimension": 14800, "y-dimension": 21000}
        received = [
            (settings["sides"], settings["print-color-mode"], paper["media-source"], paper["media-size"])
            for settings in (job["settings"] for job in network.jobs)
            for paper in settings["media-col"]
        ]
        expected = [
            (["two-sided-long-edge"], ["monochrome"], "tray-2", a5),
            (["one-sided"], ["color"], "tray-1", a5),
        ]
        self.assertEqual(received, expected)

    def test_refuses_a_page_larger_than_the_sheet(self):
        """Rien n'est imprimé, pas même les pages qui conviennent. Sans cette page, elles le sont."""
        document = self.open_rendered_as(blank_pages(A4, A4, (900, 842)))
        with self.assertFails(0x80020009, 0x80004001) as caught:
            document.PrintOut()
        self.assertIn("La page 3", caught.exception.excepinfo[2])
        self.assertIn("rien n'a été imprimé", caught.exception.excepinfo[2])
        self.assertEqual(self.jobs(), ())
        print_only(document, Range=3, To="2")
        self.assertEqual([job["TotalPages"] for job in self.jobs()], [2])

    def test_refuses_a_printer_that_would_ask_for_a_file_name(self):
        """Une fenêtre s'ouvrirait, et l'application attendrait une réponse sans fin."""
        self.addCleanup(self.set_port, self.paper)
        for port in ("PORTPROMPT:", "FILE:"):
            self.set_port(port)
            with self.subTest(port):
                with self.assertFails(0x80020009, 0x80004001) as caught:
                    self.open().PrintOut()
                self.assertIn("rien n'a été imprimé", caught.exception.excepinfo[2])

    def fail_to_print(self, accident):
        """Imprime mille pages, avec un accident dès que leur travail est dans la file. Renvoie le message d'erreur."""
        document = self.open_rendered_as(blank_pages(*[A4] * 1000))

        def cause():
            self.assertTrue(wait_until(self.jobs), "aucun travail dans la file")
            accident()

        with ThreadPoolExecutor() as pool:
            caused = pool.submit(cause)
            with self.assertFails(0x80020009, 0x80004005) as caught:
                document.PrintOut()
            caused.result()
        return caught.exception.excepinfo[2]

    def test_fails_if_windows_cannot_read_the_pdf(self):
        with self.assertFails(0x80020009, 0x80004005) as caught:
            self.open_rendered_as(b"%PDF-1.4\n<< /Type /Page >>\n").PrintOut()
        self.assertIn("Windows n'a pas pu imprimer", caught.exception.excepinfo[2])

    def test_fails_if_its_job_is_deleted_from_the_queue(self):
        self.fail_to_print(lambda: self.control(win32print.PRINTER_CONTROL_PURGE))

    def test_gives_up_after_a_minute_without_progress(self):
        """Des pages ont pu sortir. Quand Windows répond de nouveau, le travail disparaît de la file."""
        with suspended_spooler() as suspend:
            message = self.fail_to_print(suspend)
        self.assertIn("Des pages ont pu sortir", message)
        self.assertTrue(wait_until(lambda: not self.jobs(), 30), self.jobs())


class OldFormatTest(FolderTest):
    """Un `.doc` dans l'ancien format de Word, ouvert puis rempli. Son fichier ne change jamais."""

    def setUp(self):
        super().setUp()
        self.original = self.folder / "ancien.doc"
        self.original.write_bytes(old_doc("Bonjour {{nom}}\r"))
        self.content = self.original.read_bytes()
        self.documents = self.start().Documents
        self.document = self.documents.Open(str(self.original))
        replace(self.document, "{{nom}}", "Dupont")

    def test_becomes_an_ordinary_document_once_saved_as_a_docx(self):
        docx, doc = self.folder / "a.docx", self.folder / "a.doc"
        self.document.ExportAsFixedFormat(str(self.folder / "a.pdf"), WD_EXPORT_FORMAT_PDF)
        self.document.SaveAs2(str(docx), WD_FORMAT_XML_DOCUMENT)
        replace(self.document, "{{nom}}", "Martin")
        self.document.Save()
        self.assertEqual([value for _, value in read_replacements(docx)], ["Dupont", "Martin"])
        self.document.SaveAs2(str(doc))
        self.assertEqual(doc.read_bytes(), docx.read_bytes())
        self.assertEqual(self.original.read_bytes(), self.content)

    def test_refuses_to_keep_the_old_format(self):
        """Word, lui, le garde quand aucun format n'est demandé. Saved n'y change rien, même à True."""
        document = self.document
        for saved in (False, True):
            document.Saved = saved
            for save in (document.Save, document.SaveAs2, lambda: document.SaveAs(str(self.folder / "a.doc"))):
                with self.subTest(save, saved=saved):
                    with self.assertFails(0x80020009, 0x80004001) as caught:
                        save()
                    self.assertIn("donner FileFormat=12 et un autre nom", caught.exception.excepinfo[2])
        self.assertEqual(read_files(self.folder), {"ancien.doc": self.content})

    def test_never_replaces_the_open_file(self):
        """Quel que soit le nom donné à ce fichier, et tant que le document qui en vient est ouvert."""
        names = str(self.original), str(self.original).upper(), through_network(self.original)

        def assert_refused(document, docx, pdf, export):
            for name, (method, file_format, code) in itertools.product(
                names,
                (
                    (document.SaveAs2, WD_FORMAT_XML_DOCUMENT, docx),
                    (document.SaveAs2, WD_FORMAT_DOCUMENT_DEFAULT, docx),
                    (document.SaveAs2, WD_FORMAT_PDF, pdf),
                    (document.ExportAsFixedFormat, WD_EXPORT_FORMAT_PDF, export),
                ),
            ):
                with self.subTest(document.Name, name=name, file_format=file_format):
                    with self.assertFails(0x80020009, code):
                        method(name, file_format)
            self.assertEqual(self.original.read_bytes(), self.content)

        # Pour un PDF, les codes de Word. Il n'a pas été interrogé sur la suite, qui a donc celui de tout refus.
        assert_refused(self.document, docx=0x80004001, pdf=0x800A1066, export=0x80004005)
        self.document.SaveAs2(str(self.folder / "a.docx"), WD_FORMAT_XML_DOCUMENT)
        other = self.documents.Open(str(TEMPLATE))
        for document in (self.document, other):
            assert_refused(document, docx=0x80004001, pdf=0x80004001, export=0x80004001)
        self.document.Close()
        other.SaveAs2(names[0], WD_FORMAT_XML_DOCUMENT)
        self.assertNotEqual(self.original.read_bytes(), self.content)


class LeaveTest(FolderTest):
    """Fermer un document, et quitter."""

    def test_omits_save_changes_only_when_nothing_would_be_lost(self):
        """Sinon, Word ouvre une fenêtre, ou enregistre sans question dans le fichier ouvert."""
        steps = {
            "absent": lambda document: replace(document, "{{absent}}", "Dupont"),
            "remplacé": lambda document: replace(document, "{{nom}}", "Dupont"),
            "DOCX": lambda document: document.SaveAs2(str(self.folder / "a.docx"), WD_FORMAT_XML_DOCUMENT),
            "PDF": lambda document: document.ExportAsFixedFormat(str(self.folder / "a.pdf"), WD_EXPORT_FORMAT_PDF),
        }
        for done, safe in (
            ("", True),
            ("absent", True),
            ("remplacé DOCX PDF", True),
            ("remplacé DOCX absent", True),
            ("remplacé", False),
            ("remplacé PDF", False),
            ("remplacé DOCX remplacé", False),
        ):
            for method, gone in (("Close", 0x80010108), ("Quit", 0x800706BA)):
                word = self.start()
                document = word.Documents.Open(str(TEMPLATE), False, True)
                for step in done.split():
                    steps[step](document)
                leave = getattr(document if method == "Close" else word, method)
                with self.subTest(done, method=method):
                    if not safe:
                        with self.assertFails(0x80020009, 0x80004001):
                            leave()
                        leave(0)
                    else:
                        leave()
                    with self.assertFails(gone):
                        document.Close(0)

    def test_quits_when_the_modified_document_is_closed(self):
        word = self.start()
        document = word.Documents.Open(str(TEMPLATE), False, True)
        replace(document, "{{nom}}", "Dupont")
        document.Close(0)
        word.Quit()
        self.assertAdapterStops()

    def test_the_parts_of_a_closed_document_are_dead(self):
        document = self.open()
        area = document.Content
        find = area.Find
        replacement = find.Replacement
        document.Close(0)
        for part, member in ((area, "Find"), (find, "Text"), (find, "Replacement"), (replacement, "Text")):
            with self.subTest(member), self.assertFails(0x80020009, 0x800A16C1):
                getattr(part, member)
        with self.assertFails(0x80020009, 0x800A16C1):
            execute_only(find, FindText="{{nom}}", ReplaceWith="Dupont", Replace=WD_REPLACE_ALL)


class AbandonTest(FolderTest):
    """L'application cliente disparaît, ou lâche ses objets, sans appeler Quit."""

    def test_quits_when_the_client_application_is_killed(self):
        start, before = len(SERVICE.log), len(SERVICE.sessions("quit"))
        # Trois occupées, car toutes ne sont pas tuées pendant un appel.
        clients = [
            self.start_program(WAIT_TO_BE_KILLED, TEMPLATE, state)
            for state in ("au repos", "occupée", "occupée", "occupée")
        ]
        for client in clients:
            client.stdout.readline()
        time.sleep(0.2)
        for client in clients:
            client.kill()
        self.assertAdapterStops(5)
        self.assertEqual(len(SERVICE.sessions("quit")) - before, len(clients))
        self.assertEqual({one["result"] for one in SERVICE.log[start:]}, {"ok"})

    def test_still_serves_the_program_that_was_given_the_application(self):
        first = self.start_program(GIVE_THE_APPLICATION_AND_WAIT)
        stream = pythoncom.CreateStreamOnHGlobal()
        stream.Write(bytes.fromhex(first.stdout.readline().decode()))
        stream.Seek(0, 0)
        word = win32com.client.Dispatch(pythoncom.CoUnmarshalInterface(stream, pythoncom.IID_IDispatch))
        documents = word.Documents
        first.kill()
        # Plus long que le temps mis pour quitter.
        time.sleep(2)
        documents.Open(str(TEMPLATE), False, True).Close(0)
        word.Quit(0)
        self.assertAdapterStops()

    def start_program(self, script, *arguments):
        """Lance un script Python dans un autre processus, tué au plus tard à la fin du test."""
        command = [sys.executable, "-X", "utf8", "-c", script, *map(str, arguments)]
        program = self.enterContext(subprocess.Popen(command, stdout=subprocess.PIPE))
        self.addCleanup(program.kill)
        return program

    def test_quits_when_the_client_application_drops_its_objects(self):
        with SERVICE.operations() as operations:
            find = win32com.client.DispatchEx(PROG_ID).Documents.Open(str(TEMPLATE), False, True).Content.Find
            # Plus long que le temps mis pour quitter : garder un seul objet suffit.
            time.sleep(2)
            self.assertIs(execute_only(find, FindText="{{nom}}", ReplaceWith="Dupont", Replace=WD_REPLACE_ALL), True)
            del find
            self.assertAdapterStops()
        self.assertEqual([one["operation"] for one in operations], ["create", "open", "replace", "quit"])

    def test_a_loop_over_the_documents_is_enough_to_continue(self):
        """Comme « For Each document In CreateObject("Comutator.Application").Documents » en VBScript."""
        documents = win32com.client.DispatchEx(PROG_ID).Documents
        documents.Open(str(TEMPLATE), False, True)
        loop = iter(documents)
        del documents
        # Plus long que le temps mis pour quitter.
        time.sleep(2)
        self.assertEqual([document.Name for document in loop], [TEMPLATE.name])
        del loop
        self.assertAdapterStops()

    def test_quits_when_a_script_forgets_to(self):
        before = len(SERVICE.sessions("quit"))
        in_each_program(lambda system, extension: run_script(system, extension, FORGET_TO_QUIT[extension], TEMPLATE))
        self.assertAdapterStops()
        self.assertEqual(len(SERVICE.sessions("quit")) - before, 4)


class StrangeValueTest(FolderTest):
    """Des valeurs jamais comparées à Word, que l'adaptateur COM refuse sans rien envoyer au proxy."""

    def setUp(self):
        super().setUp()
        self.output = str(self.folder / "a.docx")

    @contextlib.contextmanager
    def sending_nothing(self):
        """Ouvre un document, et vérifie que le proxy ne reçoit rien d'autre avant Quit."""
        with SERVICE.operations() as operations:
            word = self.start()
            document = word.Documents.Open(str(TEMPLATE), False, True)
            yield word, document, document.Content.Find
            word.Quit(0)
        self.assertEqual([one["operation"] for one in operations], ["create", "open", "quit"])
        self.assertEqual(list(self.folder.iterdir()), [])

    def assertRefuses(self, value, calls):
        for name, call in calls.items():
            with self.subTest(name, value=value), self.assertFails(0x80020009, 0x80004001):
                call(value)

    def test_refuses_a_date_an_amount_a_list_and_an_object(self):
        with self.sending_nothing() as (word, document, find):
            execute_all = functools.partial(execute_only, find, Replace=WD_REPLACE_ALL)
            taking_dates = {
                "ReplaceWith": lambda value: execute_all(FindText="a", ReplaceWith=value),
                "Replacement.Text": lambda value: setattr(find.Replacement, "Text", value),
            }
            calls = {
                "Visible": lambda value: setattr(word, "Visible", value),
                "Open": word.Documents.Open,
                "Text": lambda value: setattr(find, "Text", value),
                "FindText": lambda value: execute_all(FindText=value, ReplaceWith="a"),
                "SaveAs2": lambda value: document.SaveAs2(self.output, value),
                "Close": document.Close,
                "Quit": word.Quit,
            }
            for value in (decimal.Decimal("12.5"), (1, 2), document):
                self.assertRefuses(value, calls | taking_dates)
            self.assertRefuses(BIRTH, calls)
            self.assertEqual((find.Text, find.Replacement.Text), ("", ""))

    def test_refuses_the_error_of_an_excel_cell(self):
        with SERVICE.operations() as operations:
            answer = run_script("System32", "ps1", EXECUTE_WITH_AN_ERROR, TEMPLATE)
        self.assertEqual([one["operation"] for one in operations], ["create", "open", "quit"])
        self.assertEqual(len(answer), 1)
        self.assertRegex(answer[0], r"^80004001 .* VT_ERROR\.$")

    def test_refuses_an_empty_value_as_an_argument(self):
        """Le proxy la prendrait pour un argument omis. Word, non : un Replace vide ne remplace rien."""
        with self.sending_nothing() as (word, document, find):
            calls = {
                "Replace": lambda value: execute_only(find, FindText="{{nom}}", ReplaceWith="Dupont", Replace=value),
                "FileFormat": lambda value: document.SaveAs2(self.output, value),
                "Password": lambda value: document.SaveAs2(self.output, WD_FORMAT_XML_DOCUMENT, False, value),
                "Close": document.Close,
                "Quit": word.Quit,
            }
            for value in (EMPTY, None):
                self.assertRefuses(value, calls)


class DocumentTest(FolderTest):
    maxDiff = None

    @classmethod
    def setUpClass(cls):
        """Demande d'abord les documents au proxy, sans COM."""
        environment = os.environ | {"COMUTATOR_PORT": str(SERVICE.port), "COMUTATOR_TOKEN": TOKEN}
        example = (sys.executable, "-X", "utf8", ROOT / "docs" / "example.py")
        with tempfile.TemporaryDirectory() as folder, SERVICE.operations() as cls.expected_operations:
            run(*example, TEMPLATE, PATIENTS, folder, env=environment)
            cls.expected = read_files(folder)

    def run_client_application(self, client):
        """Lance l'application cliente, et relève ce que fait le proxy.

        Elle doit faire les mêmes appels qu'à Word, et recevoir les documents que rend le proxy.
        """
        calls, output = self.folder / "calls.jsonl", self.folder / "documents"
        with SERVICE.operations() as operations:
            run(*traced_command(client, calls, output))
        self.assertEqual(calls.read_text(encoding="utf-8"), word_calls())
        self.assertEqual(len(self.expected), 6)
        self.assertEqual(read_files(output), self.expected)
        return operations

    def test_client_application_changed_by_one_line(self):
        client = write_changed_client(self.folder)
        self.assertEqual(self.run_client_application(client), self.expected_operations)

    def test_client_application_unchanged(self):
        with named_word():
            self.assertEqual(self.run_client_application(CLIENT), self.expected_operations)

    def test_a_cut_changes_neither_the_answers_nor_the_documents(self):
        """Chaque demande est coupée avant, puis après son exécution. La troisième fois, elle passe."""
        faults = "demande perdue", "réponse perdue", None, "demande coupée", "réponse coupée", None
        relay = self.add_relay(faults=itertools.cycle(faults))
        operations = self.run_client_application(write_changed_client(self.folder))
        self.assertEqual(len(relay.requests), 3 * len(self.expected_operations))
        # Le proxy note deux fois la création de la session. La seconde est sans effet.
        done = [one for one in operations if one["operation"] != "create"]
        self.assertEqual(done, self.expected_operations[1:])

    def test_vbscript_and_powershell_produce_the_same_documents(self):
        scripts = {"vbs": FILL_WITH_VBSCRIPT, "ps1": FILL_WITH_POWERSHELL}

        def fill(system, extension):
            with tempfile.TemporaryDirectory() as folder:
                answer = run_script(system, extension, scripts[extension], TEMPLATE, PATIENTS, folder)
                return answer, read_files(folder)

        for (system, extension), (answer, files) in in_each_program(fill).items():
            with self.subTest(system=system, extension=extension):
                self.assertEqual(answer, [])
                self.assertEqual(files, self.expected)

    def test_types_the_values_of_several_documents(self):
        """Avec les appels de Teamworks : un document après l'autre, dans la même application."""
        templates, output = self.folder / "modeles", self.folder / "documents"
        templates.mkdir()
        output.mkdir()
        shutil.copy(TEMPLATE, templates / "lettre.docx")
        (templates / "fiche.doc").write_bytes(old_doc("Bonjour {{nom}}\r"))
        # Un DOCX sous un nom de l'ancien format, comme ceux que le service écrit.
        shutil.copy(TEMPLATE, templates / "contrat.doc")
        values = {
            "lettre.docx": {"{{nom}}": "Dupont", "{{absent}}": "Lyon"},
            "fiche.doc": {"{{nom}}": "1, rue du Lac\n69000 Lyon"},
            "contrat.doc": {"{{prenom}}": "", "{{nom}}": "Dupont, dit {{nom}}"},
        }
        (templates / "valeurs.json").write_text(json.dumps(values), encoding="utf-8")
        # Comme dans la VM, où l'on note aussi les appels COM.
        trace = ROOT / "tests" / "trace_com.py", self.folder / "appels.jsonl"
        with SERVICE.operations() as operations:
            run(sys.executable, "-B", "-X", "utf8", *trace, TYPING_CLIENT, PROG_ID, templates, output)
        steps = [one["operation"] for one in operations if one["operation"] in ("create", "open", "close", "quit")]
        self.assertEqual(steps, ["create", *("open", "close") * 3, "quit"])
        # Chaque valeur tapée, et le nom des autres ordres.
        received = {
            file.name: [order["paragraphs"] if action == "type" else action for action, order in read_orders(file)]
            for file in output.iterdir()
        }
        address, itself = ["1, rue du Lac", "69000 Lyon"], ["Dupont, dit {{nom}}"]
        self.assertEqual(
            received,
            {
                "lettre.docx": ["open", "home", "find", ["Dupont"], "find", ["Dupont"], "find", "home", "find", "save"],
                "fiche.doc": ["open", "home", "find", address, "find", address, "find", "save"],
                "contrat.doc": [
                    *("open", "home", "find", "find", "find"),
                    *("home", "find", itself, "find", itself, "find", "save"),
                ],
            },
        )

    def test_says_whether_the_placeholder_was_found(self):
        document = self.open()
        self.assertIs(replace(document, "{{nom}}", "Dupont"), True)
        self.assertIs(replace(document, "{{absent}}", "Dupont"), False)

    def test_refuses_half_an_emoji(self):
        """Transformée en un autre caractère, elle donnerait un document faux."""
        document = self.open()
        with self.assertFails(0x80020009, 0x80004001):
            replace(document, "{{nom}}", "\ud83d")

    def test_keeps_several_documents_open(self):
        documents = self.start().Documents
        # Deux fichiers : Word n'ouvre jamais deux fois le même.
        templates = (shutil.copy(TEMPLATE, self.folder / name) for name in ("premier.docx", "second.docx"))
        first, second = (documents.Open(str(template), False, True) for template in templates)
        replace(first, "{{nom}}", "Dupont")
        replace(second, "{{nom}}", "Œuvré-Łucki 😀")
        replace(first, "{{prenom}}", "Marie")
        first.Close(0)
        replace(second, "{{prenom}}", "Zoé")
        self.assertEqual([value for _, value in self.replacements(second)], ["Œuvré-Łucki 😀", "Zoé"])

    def test_replaces_an_existing_file(self):
        document, file = self.open(), self.folder / "sortie.docx"
        file.write_bytes(b"ancien")
        document.SaveAs2(str(file), WD_FORMAT_XML_DOCUMENT)
        self.assertNotIn(b"ancien", file.read_bytes())
        self.assertEqual(list(self.folder.iterdir()), [file])

    def test_sends_no_file_name(self):
        relay = self.add_relay()
        folder = self.folder / "confidentiel"
        folder.mkdir()
        document = self.open(shutil.copy(TEMPLATE, folder / "confidentiel.docx"))
        replace(document, "{{nom}}", "Dupont")
        document.SaveAs2(str(folder / "confidentiel-1.docx"), WD_FORMAT_XML_DOCUMENT)
        document.ExportAsFixedFormat(str(folder / "confidentiel-2.pdf"), WD_EXPORT_FORMAT_PDF)
        sent = b"".join(relay.requests)
        self.assertIn(b"Dupont", sent)
        self.assertNotIn(b"confidentiel", sent)


class RenderedPdfTest(unittest.TestCase):
    """Un PDF du service. fixtures/pdf/ en garde un de chaque moteur, car ils ne tournent pas sous Windows."""

    def test_windows_draws_it_with_its_own_fonts(self):
        """Il met Arial à la place d'une police qu'il écarte, comme dans un PDF que le service n'a pas corrigé."""
        expected = read_ppm((RENDERED / "template.ppm").read_bytes())
        for name, has_its_fonts in {"onlyoffice": True, "euro-office": True, "sans-correction": False}.items():
            with self.subTest(name):
                difference = largest_difference(draw_with_windows((RENDERED / f"{name}.pdf").read_bytes()), expected)
                self.assertEqual(difference < TOLERANCE, has_its_fonts, difference)


class OutageTest(FolderTest):
    """Le proxy disparaît, ou ne répond pas à temps."""

    def test_waits_for_a_proxy_absent_for_a_moment(self):
        relay = self.add_relay()
        document = self.open()
        relay.stop()
        # Windows renonce à joindre un port fermé au bout de 2 à 4 secondes.
        threading.Timer(6, relay.start).start()
        started = time.monotonic()
        self.assertIs(replace(document, "{{nom}}", "Dupont"), True)
        self.assertGreater(time.monotonic() - started, 5.9)

    def test_gives_up_after_30_seconds(self):
        relay = self.add_relay()
        document = self.open()
        relay.stop()
        with ThreadPoolExecutor(1, initializer=pythoncom.CoInitialize) as pool:
            other = pool.submit(win32com.client.DispatchEx, PROG_ID)
            started = time.monotonic()
            with self.assertFails(0x800706BA):
                replace(document, "{{nom}}", "Dupont")
            seconds = time.monotonic() - started
        self.assertTrue(30 <= seconds < 35, seconds)
        with self.assertFails(0x800706BA):
            other.result()
        self.assertIn("ne répond pas", read_journal()[-1]["message"])
        self.assertAdapterStops()
        relay.start()
        self.assertIs(replace(self.open(), "{{nom}}", "Dupont"), True)

    def test_an_interrupted_save_leaves_the_file_as_it_was(self):
        """Aucune réponse n'arrive en entier, comme si le service s'arrêtait pendant l'envoi du document."""
        relay, file = self.add_relay(), Path(shutil.copy(TEMPLATE, self.folder / "a.docx"))
        document = self.start().Documents.Open(str(file), False, False)
        replace(document, "{{nom}}", "Dupont")
        relay.faults = itertools.repeat("réponse coupée")
        with self.assertFails(0x800706BA):
            document.Save()
        self.assertEqual(read_files(self.folder), {file.name: TEMPLATE.read_bytes()})
        self.assertAdapterStops()

    def test_outlives_a_long_pause_and_a_slow_answer(self):
        """Trois attentes de plus d'une minute, menées en même temps. Le proxy de la première est remplacé."""
        start, relay = len(read_journal()), self.add_relay()
        forgotten = self.open()
        service = Service(max_silence_seconds=65)
        self.addCleanup(service.process.kill)
        relay.stop()
        relay.service = service
        relay.start()
        paused, waiting = self.open(), self.open()
        relay.faults = iter(["réponse lente"])
        started = time.monotonic()
        self.assertIs(replace(waiting, "{{nom}}", "Dupont"), True)
        seconds = time.monotonic() - started
        self.assertTrue(70 <= seconds < 80, seconds)
        self.assertIs(replace(paused, "{{nom}}", "Dupont"), True)
        self.assertEqual(len(self.replacements(waiting)), 1)
        # Un signe de vie refusé n'arrête pas le programme. Le journal le dit, puis l'appel suivant.
        failed = [(line["member"], line["result"]) for line in read_journal()[start:] if line["result"] != "ok"]
        self.assertEqual(failed, [("StayAlive", "0x800706BA")])
        with self.assertFails(0x800706BA):
            replace(forgotten, "{{nom}}", "Dupont")

    def test_takes_a_template_as_large_as_the_proxy_allows(self):
        template, documents = self.folder / "gros.docx", self.start().Documents
        fill = functools.partial(with_zeros, TEMPLATE.read_bytes(), compression=zipfile.ZIP_STORED)
        template.write_bytes(fill(MAX_SIZE_MB * 2**20 - len(fill(0))))
        started = time.monotonic()
        documents.Open(str(template), False, True).Close(0)
        with template.open("ab") as file:
            file.write(b"\0")
        # Le proxy répond alors avant de tout lire. L'adaptateur COM n'y voit pas une coupure.
        with self.assertFails(0x80020009, 0x8007000E):
            documents.Open(str(template), False, True)
        self.assertLess(time.monotonic() - started, 20)


class AnswersTest(FolderTest):
    """Pose à l'adaptateur COM les questions auxquelles Word a répondu dans tests/*_answers.jsonl."""

    maxDiff = None
    # Les sujets d'application_answers.py dont l'adaptateur COM connaît tous les membres.
    SUBJECTS = (
        *("sans-document", "actif", "premier-plan", "documents", "proprietes", "range", "selection", "debut", "saisie"),
        *("add", "nouveau", "sortes", "ancien-format", "save", "fermer", "arguments", "compatibilite", "apres-close"),
        "apres-quit",
    )
    # Outre ses refus, les réponses de l'adaptateur COM qui ne sont pas celles de Word, pour application_answers.py puis
    # pour word_answers.py. docs/compatibility-matrix.md dit chacune.
    DIFFERENT_FOR_APPLICATIONS = {
        "Documents(omis)": {"hresult": "0x8002000F", "scode": None},
        "Documents.Add, nouveau document dans le DOCX donné comme modèle": {
            "hresult": "0x80020009",
            "scode": "0x800A1421",
        },
        "Documents.Add, DOTX abîmé": {"hresult": "0x80020009", "scode": "0x800A1401"},
        "numéros de Documents._NewEnum": {"hresult": "0x8002802B", "scode": None},
        "propriétés, nom court": {
            "result": {"Name": "suivi.docx", "FullName": "…\\suivi.docx", "Path": "…", "ReadOnly": True, "Saved": True}
        },
        # Après un refus, les réglages restent tels quels.
        "Selection.Find, Execute(Replace=2), autres réglages : réglages": {
            "result": {
                **dict.fromkeys(("MatchCase", "MatchWholeWord", "Format"), True),
                **dict.fromkeys(("MatchWildcards", "MatchSoundsLike", "MatchAllWordForms", "Forward", "Found"), False),
                **{"Text": "{{absent}}", "Wrap": 0, "Replacement.Text": "Dupont"},
            }
        },
        "TypeText(omis)": {"hresult": "0x8002000F", "scode": None},
        "TypeText()": {"hresult": "0x8002000E", "scode": None},
        "TypeText('Lyon', 'Paris')": {"hresult": "0x8002000E", "scode": None},
    }
    DIFFERENT = {
        "Open, nom omis": {"hresult": "0x8002000F", "scode": None},
        "Open, tenu en écriture ailleurs, ReadOnly=False": {"result": "ouvert"},
        "Open, tenu en écriture ailleurs, sur un partage, ReadOnly=False": {"result": "ouvert"},
        "Open, tenu en écriture ailleurs, sur un lecteur réseau, ReadOnly=False": {"result": "ouvert"},
        "Open, ouvert dans un autre Word, ReadOnly=False": {"result": "ouvert"},
        **{
            f"{method}, format {file_format}, nom {name}": {"hresult": "0x80020009", "scode": "0x800A1420"}
            for method in SAVE_METHODS
            for file_format in (WD_FORMAT_XML_DOCUMENT, WD_FORMAT_DOCUMENT_DEFAULT)
            for name in ("d'un lecteur absent", "'.docx'", "'a\"b.docx'", "'a\\tb.docx'", "'xxxxxxxxxx'")
        },
        **{
            f"{method}, format 17, nom 'xxxxxxxxxx'": {"hresult": "0x80020009", "scode": "0x800A1066"}
            for method in SAVE_METHODS
        },
        **{
            f"{method}, format 17, nom avec des barres obliques": {"result": ["nom.docx"]}
            for method in (*SAVE_METHODS, "ExportAsFixedFormat")
        },
        "une fois Word arrêté, Documents.Open, Documents gardé": {"hresult": "0x800706BA", "scode": None},
        "une fois Word arrêté, Find.Wrap, jamais lu jusque-là": {"hresult": "0x800706BA", "scode": None},
    }

    def test_answers_like_word_or_refuses(self):
        ours, word = self.ask("word_answers.py")
        # D'autres réglages changeraient le texte des dates et des nombres.
        self.assertEqual(ours[ACCOUNT], word[ACCOUNT])
        self.assertEqual(ours.keys(), word.keys())
        # docs/findings.md donne ce nombre.
        self.assertUnlike(ours, word, self.DIFFERENT, 330)

    def test_answers_real_applications_like_word(self):
        ours, word = self.ask("application_answers.py", *self.SUBJECTS)
        # Refusés : un autre mode de compatibilité que celui du modèle (38), `Close` avec d'autres valeurs (11), un
        # départ qui perdrait un changement (6), `Range` avec un argument (4), `Wrap=2` (2), `Saved` avec une date ou
        # une liste (2), et des réglages que le service refuse (1). `HomeKey` avec d'autres arguments (13), et un
        # remplacement de la seule occurrence suivante (1). `Documents.Add` sans chemin complet ou avec d'autres
        # valeurs (28), un DOCM ou un DOTM (12), un DOTX ouvert sans son extension ou enregistré sans format (4). Un
        # `.doc` ouvert, puis enregistré sans format ou dans son fichier (15), et l'ancien format demandé (10).
        # `TypeText` avec une liste, ou avec plus de texte que Word n'en garde (2).
        self.assertUnlike(ours, word, self.DIFFERENT_FOR_APPLICATIONS, 149)


class ReferenceTest(FolderTest):
    def test_commands_that_question_word_refuse_the_com_adapter(self):
        """Sous le nom de Word, l'adaptateur COM serait comparé à lui-même."""
        commands = (
            ("scripts/phase1.py",),
            ("scripts/phase4.py", self.folder, "word", 1),
            ("scripts/phase4.py", self.folder, "onlyoffice", 1),
            ("scripts/replay_teamworks.py", self.folder, "word"),
            ("scripts/replay_teamworks.py", self.folder, "onlyoffice"),
            ("tests/probe_word.py", self.folder, self.folder),
            ("tests/probe_objects.py", self.folder),
            ("tests/read_with_word.py", self.folder, self.folder),
            ("tests/read_with_word.py", self.folder),
            ("tests/word_answers.py", "Word.Application", self.folder),
            ("tests/application_answers.py", "Word.Application", self.folder),
        )
        asked = len(SERVICE.sessions("create"))
        with named_word():
            for script, *arguments in commands:
                with (
                    self.subTest(script, arguments=arguments),
                    self.assertRaisesRegex(RuntimeError, "Lancer d'abord unregister-as-word.cmd"),
                ):
                    # Sans refus, phase4.py attendrait le Mac pendant cinq minutes.
                    run(sys.executable, "-B", "-X", "utf8", ROOT / script, *arguments, timeout=60)
        self.assertEqual(len(SERVICE.sessions("create")), asked)
        self.assertEqual(list(self.folder.iterdir()), [])


class JournalTest(ComTest):
    def test_notes_neither_text_nor_path(self):
        folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        template, start = shutil.copy(TEMPLATE, folder / "confidentiel.docx"), len(read_journal())
        word = self.start()
        documents = word.Documents
        document = documents.Open(str(template), False, True)
        self.assertEqual(documents("confidentiel.docx").FullName, document.FullName)
        execute_only(word.Selection.Find, FindText="{{confidentiel}}")
        word.Selection.TypeText("confidentiel")
        replace(document, "{{confidentiel}}", "confidentiel")
        replace(document, "{{confidentiel}}", BIRTH)
        document.SaveAs2(str(folder / "confidentiel-1.docx"), WD_FORMAT_XML_DOCUMENT)
        document.ExportAsFixedFormat(str(folder / "confidentiel-2.pdf"), WD_EXPORT_FORMAT_PDF)
        absent = folder / "absent" / "confidentiel.docx"
        for wrong, call in (
            ("modèle absent", lambda: documents.Open(str(absent), False, True)),
            ("recherche refusée", lambda: execute_only(word.Selection.Find, FindText="confidentiel^p")),
            ("saisie refusée", lambda: word.Selection.TypeText("confidentiel\a")),
            ("valeur refusée", lambda: replace(document, "{{confidentiel}}", "confidentiel^t")),
            ("dossier absent", lambda: document.SaveAs2(str(absent), WD_FORMAT_XML_DOCUMENT)),
            ("document pas ouvert", lambda: documents("confidentiel.docx")),
        ):
            with self.subTest(wrong), self.assertRaises(pythoncom.com_error):
                call()
        failed = [line["member"] for line in read_journal()[start:] if line["result"] != "ok"]
        self.assertEqual(failed, ["Open", "Execute", "TypeText", "Execute", "SaveAs2", "Item"])
        # La date en texte, puis en nombre de jours, comme COM la note.
        self.assertNotRegex(JOURNAL.read_text(encoding="utf-8"), "confidentiel|15/03/1950|18337")

    def test_notes_each_call_and_no_secret(self):
        start = len(read_journal())
        word = self.start()
        word.Visible = True
        word.Activate()
        with self.assertRaises(AttributeError):
            word.Build  # noqa: B018
        word.Quit(0)
        lines = read_journal()[start:]
        self.assertEqual(
            [(line["object"], line["member"], line["result"], line.get("message")) for line in lines],
            [
                ("Application", "CreateInstance", "ok", None),
                ("Application", "Visible", "ok", "Réglé à True : aucune fenêtre ne s'affiche."),
                ("Application", "Activate", "ok", "Aucune fenêtre ne s'affiche."),
                ("Application", "Build", "0x80020006", "Membre inconnu."),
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
            word = win32com.client.DispatchEx(PROG_ID)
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
