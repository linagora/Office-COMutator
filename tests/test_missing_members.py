"""Teste la commande qui cherche dans des scripts les membres de Word que l'adaptateur COM n'a pas.

Usage : python3 tests/test_missing_members.py
"""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS))

import find_missing_members  # noqa: E402


class MissingMembersTest(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def run_command(self, scripts, encoding="utf-8"):
        """Écrit chaque script, {nom: texte}, et renvoie le code de la commande et ce qu'elle affiche."""
        for name, text in scripts.items():
            if text is not None:
                (self.folder / name).write_text(text, encoding=encoding)
        done = subprocess.run(
            [sys.executable, "-B", "-X", "utf8", SCRIPTS / "find_missing_members.py", *scripts],
            cwd=self.folder,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        return done.returncode, done.stdout + done.stderr

    def assertMissing(self, name, script, *missing, **options):
        """Vérifie les seuls membres manquants d'un script, chacun écrit « Objet.Membre : ligne N »."""
        code, report = self.run_command({name: script}, **options)
        self.assertEqual(report.splitlines()[1:], [f"  {line}" for line in missing])
        self.assertEqual(code, 1 if missing else 0)

    def test_gives_the_lines_of_each_missing_member(self):
        script = """\
Set word = CreateObject("Word.Application")
word.Visible = False
word.ScreenUpdating = False
Set document = word.Documents.Open("C:\\lettre.docx")
document.Bookmarks("nom").Range.Text = "Dupont"
document.Bookmarks("ville").Range.Text = "Paris"
document.SaveAs2 "C:\\sortie.docx", 12
word.Quit
"""
        report = """\
lettre.vbs : 2 membres manquants, 5 pris en charge
  Application.ScreenUpdating : ligne 3
  Document.Bookmarks.Range.Text : lignes 5, 6
"""
        self.assertEqual(self.run_command({"lettre.vbs": script}), (1, report))
        supported = "".join(line for line in script.splitlines(True) if "Bookmarks" not in line and "Up" not in line)
        report = "lettre.vbs : aucun membre manquant, 5 pris en charge\n"
        self.assertEqual(self.run_command({"lettre.vbs": supported}), (0, report))

    def test_reads_neither_comments_nor_texts_nor_other_objects(self):
        self.assertMissing(
            "lettre.vbs",
            """\
' word.Bookmarks
Rem word.Bookmarks
Set word = CreateObject("Word.Application") ' word.Bookmarks
WScript.Echo "l'objet ""word"".Bookmarks"
Set excel = CreateObject("Excel.Application")
excel.Workbooks.Open "C:\\noms.xlsx"
excel.ActiveWorkbook.Close
Set letter = word.documents.open("C:\\lettre.docx")
Archive CreateObject("Scripting.FileSystemObject").GetFile("C:\\lettre.docx")
Export
letter.CLOSE
Sub Archive(letter)
    letter.Attributes = 1
    Set duplicate = letter.Copy("D:\\lettre.docx")
End Sub
Sub Export
    Set duplicate = word.Documents.Open("D:\\lettre.docx")
    duplicate.ExportAsFixedFormat "D:\\lettre.pdf", 17
End Sub
Function Stamp(duplicate)
    duplicate.DateLastModified = Now
End Function
Stamp CreateObject("Scripting.FileSystemObject").GetFile("D:\\lettre.docx")
""",
        )

    def test_follows_the_objects_of_word(self):
        """Une variable, un bloc `With`, une boucle ou une fonction ne cachent pas l'objet qui s'y trouve."""
        self.assertMissing(
            "lettre.vbs",
            """\
Set word = CreateObject("Word.Application")
Fill OpenTemplate("C:\\lettre.docx"), "nom", "Dupont"
Function OpenTemplate(path)
    Set OpenTemplate = word.Documents.Open(path)
End Function
Sub Fill(ByVal letter, placeholder, value)
    Set search = letter.Content.Find
    search.Execute "{{" & placeholder & "}}", , , , , , , , , value, 2
    search.Font.Bold = True
End Sub
With word.Documents.Add
    .Content.Find.Style = "Titre"
    With .PageSetup
        .Orientation = 1
    End With
    WScript.Echo .Sentences(1).Text
End With
For Each opened In word.Documents : opened.PrintPreview : Next
word.Documents(1).PrintPreview
""",
            "Find.Font.Bold : ligne 9",
            "Find.Style : ligne 12",
            "Document.PageSetup : ligne 13",
            "Document.PageSetup.Orientation : ligne 14",
            "Document.Sentences.Text : ligne 16",
            "Document.PrintPreview : lignes 18, 19",
        )

    def test_reads_powershell(self):
        self.assertMissing(
            "lettre.ps1",
            """\
param([string]$Template, [string]$Output)
<# $word.Bookmarks #>
function Set-Placeholder($letter, $placeholder, $value) {
    $script:search = $letter.Content.Find  # $search.Font
    [void]$search.Execute($placeholder, $true, $false, $false, $false, $false, $true, 0, $false, $value, 2)
    Set-Style
}
function Set-Style { $script:search.Style = '$search.Font' }
function Open-Template
{
    param([Parameter(Mandatory)]$application, [string]$path)
    foreach ($opened in $application.Documents) { $opened.Unprotect() }
    $application.Documents.Open($path.Trim())
}
$word = New-Object -ComObject Word.Application
$document = Open-Template -path $Template -application $word
Set-Placeholder $document '{{nom}}' "Dupont"
Write-Host "Pages : $($document.ComputeStatistics(2))"
foreach ($bookmark in $document.Bookmarks) { $bookmark.Name.ToUpper() }
$word.Documents | ForEach-Object { $_.PrintPreview() }
Get-ChildItem *.docx | ForEach-Object { $_.Extension }
$document.SaveAs2([ref]$Output, [ref]12)
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
$other = [Activator]::CreateInstance([type]::GetTypeFromProgID('Word.Application'))
$other.ScreenRefresh()
$word.Documents | # $word.Bookmarks
    ForEach-Object { Get-ChildItem | ForEach-Object { $_.Extension }; $_.Repaginate() }
$word.Documents | ForEach-Object {
    try { $_.Protect(3) }
    catch [System.Exception] { $_.Exception.Message }
}
function Stop-Word { Write-Host End Function; $word.Quit() }
""",
            "Find.Style : ligne 8",
            "Document.Unprotect : ligne 12",
            "Document.ComputeStatistics : ligne 18",
            "Document.Bookmarks : ligne 19",
            "Document.Bookmarks.Name : ligne 19",
            "Document.PrintPreview : ligne 20",
            "Application.ScreenRefresh : ligne 25",
            "Document.Repaginate : ligne 27",
            "Document.Protect : ligne 29",
        )

    def test_reads_python(self):
        self.assertMissing(
            "lettre.py",
            """\
'''word.Bookmarks'''
import win32com.client

class Editor:
    def __init__(self, application):
        self.word = application  # word.Bookmarks

    def open_letter(self, path):
        return self.word.Documents.Open(
            str(path),
            ReadOnly=True,
        )

def fill(values, letter):
    for placeholder, value in values.items():
        letter.Content.Find.Execute(placeholder, ReplaceWith=value, Replace=2)
    return [bookmark.Range.Text.strip() for bookmark in letter.Bookmarks]

def archive(letter):
    letter.rename("lettre.docx")

@contextmanager
def open_copy(editor):
    copy = editor.open_letter("copie.docx")
    def reload_copy():
        copy.Reload()
    reload_copy()
    yield copy

def open_annex(editor):
    annex = editor.open_letter("annexe.docx")
    return annex, annex.Name

editor = Editor(win32com.client.gencache.EnsureDispatch("Word.Application"))
folder, letter = Path("lettres"), editor.open_letter("lettre.docx")
fill({"{{nom}}": "Dupont"}, letter=letter)
print(f"{letter.Name.lower()} : {letter.ComputeStatistics(2)} pages")
editor.word.ScreenUpdating = False
archive(folder.parent)
with open_copy(editor) as duplicate:
    duplicate.Protect(3)
annex, name = open_annex(editor)
annex.Unprotect()
for rank, opened in enumerate(list(editor.word.Documents)):
    opened.Repaginate()

class Printer:
    @classmethod
    def show(cls, letter):
        letter.PrintPreview()

Printer.show(annex)
excel = win32com.client.gencache.EnsureDispatch("Excel.Application")
""",
            "Document.Bookmarks : ligne 17",
            "Document.Bookmarks.Range.Text : ligne 17",
            "Document.Reload : ligne 26",
            "gencache.EnsureDispatch : ligne 34",
            "Document.ComputeStatistics : ligne 37",
            "Application.ScreenUpdating : ligne 38",
            "Document.Protect : ligne 41",
            "Document.Unprotect : ligne 43",
            "Document.Repaginate : ligne 45",
            "Document.PrintPreview : ligne 50",
        )

    def test_reads_autoit(self):
        self.assertMissing(
            "lettre.au3",
            """\
#cs
$oWord.Bookmarks
#ce
Local $oWord = ObjCreate("Word.Application"), $oDoc = _Open($oWord, 'lettre.docx') ; $oWord.Bookmarks
With $oDoc
    .Bookmarks.Item("nom").Range.Text = "Dupont"
    .SaveAs2(@ScriptDir & "\\sortie.docx", _
        12)
EndWith
$oDoc.PrintPreview()

Func _Open(Const ByRef $oAppl, $sFile)
    Global $oFile = $oAppl.Documents.Open($sFile)
    If @error Then Return SetError(1, @error, 0)
    Return SetError(0, 0, $oFile)
EndFunc
Func _Save()
    $oFile.SaveCopyAs("copie.docx")
EndFunc
""",
            "Document.Bookmarks.Item.Range.Text : ligne 6",
            "Document.PrintPreview : ligne 10",
            "Document.SaveCopyAs : ligne 18",
        )

    def test_reads_a_macro_exported_from_word(self):
        """Word y est l'application qui lance la macro : elle emploie ses objets sans les créer."""
        self.assertMissing(
            "Module1.bas",
            """\
Attribute VB_Name = "Module1"
Sub Fill()
    Dim options: options = Word.WdSaveFormat.wdFormatXMLDocument
    ChangeFileOpenDirectory "C:\\lettres\\" & options
    Documents.Open FileName:="lettre.docx", ReadOnly:=False
    Selection.Find.Replacement.ClearFormatting
    With Selection.Find
        .Text = "{{nom}}"
        .Replacement.Text = "Dupont"
        .Font.Bold = True
    End With
    Selection.Find _
        .Execute Replace:=wdReplaceAll
    Selection.InsertAfter Text:="Bonjour"
    ActiveDocument.SaveAs2 FileName:="sortie.docx", FileFormat:=12
    ProtectLetter ActiveDocument
    Application.ScreenUpdating = True
    Word.Application.StatusBar = "Fini"
    ActiveWindow.Close
End Sub
Private Sub ProtectLetter(ByVal letter As Word.Document, Optional kind As Long = 3)
    letter.Protect Type:=kind
End Sub
""",
            "Application.ChangeFileOpenDirectory : ligne 4",
            "Find.Font.Bold : ligne 10",
            "Selection.InsertAfter : ligne 14",
            "Application.ScreenUpdating : ligne 17",
            "Application.StatusBar : ligne 18",
            "Application.ActiveWindow.Close : ligne 19",
            "Document.Protect : ligne 22",
        )

    def test_a_variable_of_a_macro_may_have_the_name_of_a_member(self):
        self.assertMissing(
            "Module1.bas",
            """\
Sub Sign()
    Dim system, tasks(1 To 2) As String
    system = "Windows"
    tasks(1) = "Signer"
    Selection.InsertAfter system & Creator
End Sub
Function Creator()
    Creator = "Dupont"
End Function
""",
            "Selection.InsertAfter : ligne 5",
        )

    def test_a_variable_of_a_function_hides_the_one_of_the_program(self):
        for name, script, *missing in (
            (
                "lettre.vbs",
                """\
Set letter = CreateObject("Word.Application").Documents.Open("C:\\lettre.docx")
Sub Archive
    Dim files, letter
    Set files = CreateObject("Scripting.FileSystemObject")
    Set letter = files.GetFile("C:\\lettre.docx")
    letter.Attributes = 1
End Sub
Sub Publish
    letter.PrintPreview
End Sub
""",
                "Document.PrintPreview : ligne 9",
            ),
            (
                "lettre.au3",
                """\
$oFile = ObjCreate("Word.Application").Documents.Open("lettre.docx")
Func _Archive()
    Local Const $oFile = ObjCreate("Shell.Application").NameSpace(@TempDir)
    $oFile.CopyHere("lettre.docx")
EndFunc
Func _Publish()
    $oFile.PrintPreview()
EndFunc
""",
                "Document.PrintPreview : ligne 7",
            ),
            (
                "lettre.py",
                """\
import docx, win32com.client
letter = win32com.client.Dispatch("Word.Application").Documents.Open("lettre.docx")

def read(path):
    letter = docx.Document(path)
    return letter.paragraphs

def publish():
    global letter
    letter.PrintPreview()
    letter = None
""",
                "Document.PrintPreview : ligne 10",
            ),
        ):
            with self.subTest(name):
                self.assertMissing(name, script, *missing)

    def test_reads_a_class_of_vba(self):
        self.assertMissing(
            "Letter.cls",
            """\
Private opened As Word.Document
Public Property Get Letter() As Word.Document
    Set Letter = opened
End Property
Public Property Set Letter(file As Word.Document)
    Set opened = file
End Property
Public Sub PrintLetter()
    Me.Letter.PrintPreview
End Sub
""",
            "Document.PrintPreview : ligne 9",
        )

    def test_reads_a_macro_that_drives_word_from_another_application(self):
        """`Application`, `Selection` et `Range` y sont ceux d'Excel."""
        self.assertMissing(
            "Module1.bas",
            """\
Sub Send(sheet As Worksheet, area As Range)
    Dim editor As New Word.Application, letter As Object
    Application.ScreenUpdating = False
    Set letter = editor.Documents.Open(sheet.Range("A1").Value)
    area.Copy
    editor.Selection.Paste
    Selection.Copy
    letter.Close False
End Sub
""",
            "Selection.Paste : ligne 6",
        )

    def test_reads_a_variable_that_follows_its_own_members(self):
        self.assertMissing(
            "lettre.vbs",
            """\
Set word = CreateObject("Word.Application")
Set current = word.Documents.Open("C:\\lettre.docx").Words(1)
Do
    Set current = current.Next
    Set current = current.Previous
    current.Case = 1
Loop
Set area = word.Selection.Range
If area Is Nothing Then Set area = word.ActiveDocument.Range
area.Underline = 1
""",
            "Document.Words : ligne 2",
            "Document.Words.Next : ligne 4",
            "Document.Words.Previous : ligne 5",
            "Document.Words.Case : ligne 6",
            "Selection.Range : ligne 8",
            "Range.Underline : ligne 10",
        )

    def test_reads_several_files_as_one_program(self):
        word = 'import win32com.client\n\ndef start():\n    return win32com.client.Dispatch("Word.Application")\n'
        script = "from word import start\neditor = start()\neditor.ScreenUpdating = False\n"
        report = """\
lettre.py : 1 membre manquant, 0 pris en charge
  Application.ScreenUpdating : ligne 3
word.py : aucun membre de Word trouvé
"""
        self.assertEqual(self.run_command({"lettre.py": script, "word.py": word}), (1, report))
        code, error = self.run_command({"lettre.py": script})
        self.assertIn("Aucun objet de Word trouvé", error)
        self.assertEqual(code, 1)

    def test_reads_only_the_functions_called_in_an_autoit_library(self):
        library = """\
Func _Word_Create()
    Local $oAppl = ObjCreate("Word.Application")
    Return $oAppl
EndFunc
Func _Word_Print($oAppl)
    $oAppl.PrintPreview()
EndFunc
Func _Word_DocOpen($oAppl, $sFile)
    Return __Word_Open($oAppl.Documents, $sFile)
EndFunc
Func __Word_Open($oDocuments, $sFile)
    Return $oDocuments.OpenNoRepairDialog($sFile)
EndFunc
Func _Word_OnExit()
    $oWord.ScreenRefresh()
EndFunc
"""
        script = """\
#include <Word.au3>
OnAutoItExitRegister("_Word_OnExit")
Global $oWord = _Word_Create()
Global $oDoc = _Word_DocOpen($oWord, "lettre.docx")
"""
        report = """\
lettre.au3 : aucun membre de Word trouvé
Word.au3 : 2 membres manquants, 1 pris en charge
  Documents.OpenNoRepairDialog : ligne 12
  Application.ScreenRefresh : ligne 15
"""
        self.assertEqual(self.run_command({"lettre.au3": script, "Word.au3": library}), (1, report))
        self.assertIn("Application.PrintPreview : ligne 6", self.run_command({"Word.au3": library})[1])

    def test_names_the_libraries_it_was_not_given(self):
        script = """\
#include <Array.au3>
#include "Word.au3"
$oWord = ObjCreate("Word.Application")
_Word_DocPrint($oWord.ActiveDocument)
"""
        report = """\
lettre.au3 : aucun membre manquant, 1 pris en charge
Inclus et non lus : Array.au3, Word.au3. Donner aussi ceux qui emploient Word.
"""
        self.assertEqual(self.run_command({"lettre.au3": script}), (0, report))

    def test_reads_a_library_that_defines_its_functions_before_their_callers(self):
        library = """\
Func __Word_Refresh()
    $oWord.ScreenRefresh()
EndFunc
Func __Word_Update()
    __Word_Refresh()
EndFunc
Func __Word_End()
    __Word_Update()
EndFunc
Func _Word_Quit()
    __Word_End()
EndFunc
"""
        script = '#include <Word.au3>\n$oWord = ObjCreate("Word.Application")\n_Word_Quit()\n'
        code, report = self.run_command({"lettre.au3": script, "Word.au3": library})
        self.assertIn("Application.ScreenRefresh : ligne 2", report)
        self.assertEqual(code, 1)

    def test_reads_the_encodings_of_windows(self):
        """Un nom accentué, permis en VBScript, ne se lit que dans le bon codage."""
        script = """\
Set éditeur = CreateObject("Word.Application")
éditeur.ScreenUpdating = False
"""
        for encoding in "utf-8", "utf-8-sig", "utf-16", "cp1252":
            with self.subTest(encoding=encoding):
                self.assertMissing("lettre.vbs", script, "Application.ScreenUpdating : ligne 2", encoding=encoding)

    def test_reads_every_end_of_line(self):
        script = 'Set word = CreateObject("Word.Application")\nword.ScreenUpdating = False\n'
        for end in "\n", "\r\n", "\r":
            with self.subTest(repr(end)):
                (self.folder / "lettre.vbs").write_bytes(script.replace("\n", end).encode())
                self.assertIn("ligne 2", self.run_command({"lettre.vbs": None})[1])

    def test_neither_runs_nor_changes_the_script(self):
        script = 'open("trace", "w")\nimport win32com.client\nword = win32com.client.Dispatch("Word.Application")\n'
        self.run_command({"lettre.py": script + "word.Quit()\n"})
        self.assertEqual([file.name for file in self.folder.iterdir()], ["lettre.py"])
        self.assertEqual((self.folder / "lettre.py").read_text(), script + "word.Quit()\n")

    def test_refuses_what_it_cannot_read(self):
        for name, text, message in (
            ("lettre.exe", "MZ", "Langage inconnu : lettre.exe"),
            ("absent.vbs", None, "absent.vbs : fichier illisible"),
            ("lettre.py", "def open_letter(:", "lettre.py n'est pas"),
            ("lettre.vbs", "' word.Bookmarks", "Aucun objet de Word trouvé"),
        ):
            with self.subTest(name):
                code, error = self.run_command({name: text})
                self.assertIn(message, error)
                self.assertEqual(code, 1)

    def test_knows_every_member_of_the_com_adapter(self):
        """La commande laisse de côté ceux qu'il refuse toujours. `tests/test_com.py` compare aussi sa liste à
        l'adaptateur COM compilé."""
        source = find_missing_members.INTERFACES_FILE.read_text(encoding="utf-8")
        members = find_missing_members.read_interfaces(source)
        self.assertEqual(sum(map(len, members.values())), source.count("[DispId(") - source.count("Refused("))


if __name__ == "__main__":
    unittest.main()
