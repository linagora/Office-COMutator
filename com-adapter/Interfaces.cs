using System.Runtime.InteropServices;

// Les objets de Word tels que l'application cliente les voit : noms, numéros et ordre des arguments relevés dans
// docs/compatibility-matrix.md. Les identifiants d'interface ne sont pas ceux de Word : une application compilée avec
// sa bibliothèque de types reçoit ainsi une erreur nette.
namespace OfficeComutator;

[Guid("3F86164A-85D8-4EEE-AEE7-987E3D65E13F"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface _Application
{
    [DispId(3)]
    _Document ActiveDocument { get; }

    [DispId(5)]
    Selection Selection { get; }

    [DispId(24)]
    string Version { get; }

    [DispId(66), TextOnly]
    string ActivePrinter { get; set; }

    [DispId(86)]
    int BackgroundPrintingStatus { get; }

    [DispId(93)]
    Options Options { get; }

    [DispId(23)]
    bool Visible { get; set; }

    [DispId(94)]
    int DisplayAlerts { get; set; }

    [DispId(6)]
    Documents Documents { get; }

    [DispId(385)]
    void Activate();

    [DispId(448)]
    void PrintOut([In, Optional] ref object Background, [In, Optional] ref object Append,
        [In, Optional] ref object Range, [In, Optional] ref object OutputFileName,
        [In, Optional, TextOnly] ref object From, [In, Optional, TextOnly] ref object To,
        [In, Optional] ref object Item, [In, Optional] ref object Copies, [In, Optional, TextOnly] ref object Pages,
        [In, Optional] ref object PageType, [In, Optional] ref object PrintToFile, [In, Optional] ref object Collate,
        [In, Optional] ref object FileName, [In, Optional] ref object ActivePrinterMacGX,
        [In, Optional] ref object ManualDuplexPrint, [In, Optional] ref object PrintZoomColumn,
        [In, Optional] ref object PrintZoomRow, [In, Optional] ref object PrintZoomPaperWidth,
        [In, Optional] ref object PrintZoomPaperHeight);

    [DispId(1105)]
    void Quit([In, Optional] ref object SaveChanges, [In, Optional] ref object OriginalFormat,
        [In, Optional] ref object RouteDocument);
}

[Guid("60C30D81-B6DC-477D-880D-BB54A37365AD"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface Options
{
    [DispId(37)]
    bool PrintBackground { get; set; }
}

[Guid("B264DE05-FD25-4F5B-B8EF-910FB7A26F0E"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface Documents
{
    [DispId(-4)]
    object _NewEnum { [return: MarshalAs(UnmanagedType.IUnknown)] get; }

    [DispId(2)]
    int Count { get; }

    [DispId(0)]
    _Document Item([In] ref object Index);

    [DispId(14)]
    _Document Add([In, Optional] ref object Template, [In, Optional] ref object NewTemplate,
        [In, Optional] ref object DocumentType, [In, Optional] ref object Visible);

    [DispId(19)]
    _Document Open([In] ref object FileName, [In, Optional] ref object ConfirmConversions,
        [In, Optional] ref object ReadOnly, [In, Optional] ref object AddToRecentFiles,
        [In, Optional] ref object PasswordDocument, [In, Optional] ref object PasswordTemplate,
        [In, Optional] ref object Revert, [In, Optional] ref object WritePasswordDocument,
        [In, Optional] ref object WritePasswordTemplate, [In, Optional] ref object Format,
        [In, Optional] ref object Encoding, [In, Optional] ref object Visible,
        [In, Optional] ref object OpenAndRepair, [In, Optional] ref object DocumentDirection,
        [In, Optional] ref object NoEncodingDialog, [In, Optional] ref object XMLTransform);
}

[Guid("9254D757-61F5-4CE4-AC72-54A0333B19EE"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface _Document
{
    // Pas encore relevé dans Word : ce numéro vient d'une description de sa bibliothèque de types.
    [DispId(1)]
    _Application Application { get; }

    [DispId(0)]
    string Name { get; }

    [DispId(3)]
    string Path { get; }

    [DispId(29)]
    string FullName { get; }

    [DispId(40)]
    bool Saved { get; set; }

    [DispId(44)]
    bool ReadOnly { get; }

    [DispId(113)]
    void Activate();

    [DispId(41)]
    Range Content { get; }

    [DispId(2000)]
    Range Range([In, Optional] ref object Start, [In, Optional] ref object End);

    [DispId(108)]
    void Save();

    [DispId(376)]
    void SaveAs([In, Optional] ref object FileName, [In, Optional] ref object FileFormat,
        [In, Optional] ref object LockComments, [In, Optional] ref object Password,
        [In, Optional] ref object AddToRecentFiles, [In, Optional] ref object WritePassword,
        [In, Optional] ref object ReadOnlyRecommended, [In, Optional] ref object EmbedTrueTypeFonts,
        [In, Optional] ref object SaveNativePictureFormat, [In, Optional] ref object SaveFormsData,
        [In, Optional] ref object SaveAsAOCELetter, [In, Optional] ref object Encoding,
        [In, Optional] ref object InsertLineBreaks, [In, Optional] ref object AllowSubstitutions,
        [In, Optional] ref object LineEnding, [In, Optional] ref object AddBiDiMarks);

    [DispId(568)]
    void SaveAs2([In, Optional] ref object FileName, [In, Optional] ref object FileFormat,
        [In, Optional] ref object LockComments, [In, Optional] ref object Password,
        [In, Optional] ref object AddToRecentFiles, [In, Optional] ref object WritePassword,
        [In, Optional] ref object ReadOnlyRecommended, [In, Optional] ref object EmbedTrueTypeFonts,
        [In, Optional] ref object SaveNativePictureFormat, [In, Optional] ref object SaveFormsData,
        [In, Optional] ref object SaveAsAOCELetter, [In, Optional] ref object Encoding,
        [In, Optional] ref object InsertLineBreaks, [In, Optional] ref object AllowSubstitutions,
        [In, Optional] ref object LineEnding, [In, Optional] ref object AddBiDiMarks,
        [In, Optional] ref object CompatibilityMode);

    // pywin32 lit ces valeurs par défaut et les envoie, comme avec Word.
    [DispId(552)]
    void ExportAsFixedFormat(string OutputFileName, int ExportFormat,
        [Optional, DefaultParameterValue(false)] bool OpenAfterExport,
        [Optional, DefaultParameterValue(0)] int OptimizeFor, [Optional, DefaultParameterValue(0)] int Range,
        [Optional, DefaultParameterValue(1)] int From, [Optional, DefaultParameterValue(1)] int To,
        [Optional, DefaultParameterValue(0)] int Item, [Optional, DefaultParameterValue(false)] bool IncludeDocProps,
        [Optional, DefaultParameterValue(true)] bool KeepIRM, [Optional, DefaultParameterValue(0)] int CreateBookmarks,
        [Optional, DefaultParameterValue(true)] bool DocStructureTags,
        [Optional, DefaultParameterValue(true)] bool BitmapMissingFonts,
        [Optional, DefaultParameterValue(false)] bool UseISO19005_1,
        [In, Optional] ref object FixedFormatExtClassPtr);

    [DispId(446)]
    void PrintOut([In, Optional] ref object Background, [In, Optional] ref object Append,
        [In, Optional] ref object Range, [In, Optional] ref object OutputFileName,
        [In, Optional, TextOnly] ref object From, [In, Optional, TextOnly] ref object To,
        [In, Optional] ref object Item, [In, Optional] ref object Copies, [In, Optional, TextOnly] ref object Pages,
        [In, Optional] ref object PageType, [In, Optional] ref object PrintToFile, [In, Optional] ref object Collate,
        [In, Optional] ref object ActivePrinterMacGX, [In, Optional] ref object ManualDuplexPrint,
        [In, Optional] ref object PrintZoomColumn, [In, Optional] ref object PrintZoomRow,
        [In, Optional] ref object PrintZoomPaperWidth, [In, Optional] ref object PrintZoomPaperHeight);

    [DispId(1105)]
    void Close([In, Optional] ref object SaveChanges, [In, Optional] ref object OriginalFormat,
        [In, Optional] ref object RouteDocument);
}

[Guid("C753076F-72E1-40FA-85CA-77642642D7E8"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface Range
{
    [DispId(262)]
    Find Find { get; }
}

[Guid("5BC17EAF-6CAE-4284-BDE3-55D3A0480312"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface Selection
{
    [DispId(262)]
    Find Find { get; }

    // Word répond par le nombre de caractères parcourus. Le service ne les compte pas comme lui : aucune réponse vaut
    // mieux qu'un nombre faux.
    [DispId(504)]
    void HomeKey([In, Optional] ref object Unit, [In, Optional] ref object Extend);

    // Comme avec Word, pywin32 lit ici que l'argument est un texte, et change donc lui-même un nombre en texte.
    [DispId(507)]
    void TypeText([TextOnly] string Text);
}

[Guid("0B57A645-23A0-402E-8E2F-3217D7A7CF11"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface Find
{
    [DispId(10)]
    bool Forward { get; set; }

    [DispId(12)]
    bool Found { get; }

    [DispId(13)]
    bool MatchAllWordForms { get; set; }

    [DispId(14)]
    bool MatchCase { get; set; }

    [DispId(15)]
    bool MatchWildcards { get; set; }

    [DispId(16)]
    bool MatchSoundsLike { get; set; }

    [DispId(17)]
    bool MatchWholeWord { get; set; }

    [DispId(22)]
    string Text { get; set; }

    [DispId(25)]
    Replacement Replacement { get; }

    [DispId(27)]
    int Wrap { get; set; }

    [DispId(28)]
    bool Format { get; set; }

    [DispId(31)]
    void ClearFormatting();

    [DispId(444)]
    bool Execute([In, Optional] ref object FindText, [In, Optional] ref object MatchCase,
        [In, Optional] ref object MatchWholeWord, [In, Optional] ref object MatchWildcards,
        [In, Optional] ref object MatchSoundsLike, [In, Optional] ref object MatchAllWordForms,
        [In, Optional] ref object Forward, [In, Optional] ref object Wrap, [In, Optional] ref object Format,
        [In, Optional, TakesDate] ref object ReplaceWith, [In, Optional] ref object Replace,
        [In, Optional] ref object MatchKashida, [In, Optional] ref object MatchDiacritics,
        [In, Optional] ref object MatchAlefHamza, [In, Optional] ref object MatchControl);
}

[Guid("A24F8440-FC5C-463A-A2A1-E8A4426DC142"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface Replacement
{
    [DispId(15), TakesDate]
    string Text { get; set; }

    [DispId(20)]
    void ClearFormatting();
}
