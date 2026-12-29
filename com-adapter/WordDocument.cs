using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>Un document ouvert. Son contenu est dans le service ; seuls les fichiers sont sur ce poste.</summary>
[ClassInterface(ClassInterfaceType.None)]
public sealed class WordDocument : ComObject
{
    const int DocxFormat = 12;
    const int PdfFormat = 17;

    // Pour un PDF, SaveAs2 donne la même erreur quelle que soit la cause. ExportAsFixedFormat aussi, mais une autre.
    const uint PdfNotSaved = 0x800A1066;

    readonly WordDocuments documents;
    readonly Session session;
    readonly string identifier;

    // Quand aucun format n'est demandé, Word garde celui du fichier, un DOTX ou un .doc de l'ancien format.
    bool keepsFormat;

    /// <summary>
    /// `name` est le chemin de son fichier, ou le nom que Word donne à un nouveau document. `isOldFormat` dit si ce
    /// fichier est dans l'ancien format de Word.
    /// </summary>
    internal WordDocument(
        WordDocuments documents, Session session, string identifier, string name, bool isOldFormat = false)
        : base(typeof(_Document))
    {
        this.documents = documents;
        this.session = session;
        this.identifier = identifier;
        FullName = name;
        OldFormatFile = isOldFormat ? name : null;
        keepsFormat = isOldFormat || SameName(System.IO.Path.GetExtension(name), ".dotx");
    }

    public WordApplication Application => documents.Application;

    public string Name => System.IO.Path.GetFileName(FullName);

    public string Path => FullName == "" ? "" : System.IO.Path.GetDirectoryName(FullName);

    public string FullName { get; private set; }

    public bool ReadOnly { get; internal set; }

    /// <summary>Un nouveau document n'en a pas avant d'être enregistré.</summary>
    internal bool HasFile => Path != "";

    /// <summary>Le fichier d'après lequel ce document a été créé, ou null.</summary>
    internal string Template { get; set; }

    /// <summary>Le .doc de l'ancien format ouvert, même une fois le document enregistré ailleurs, ou null.</summary>
    internal string OldFormatFile { get; }

    /// <summary>Le fermer ne perdrait aucun changement. L'application cliente peut aussi le décider.</summary>
    public bool Saved { get; set; } = true;

    internal bool IsClosed { get; private set; }

    // Comme dans Word, chaque lecture donne un nouvel objet, donc une recherche neuve.
    public WordRange Content => new WordRange(this);

    /// <summary>Donne tout le corps, comme Content. Une partie du texte n'a jamais été comparée à Word.</summary>
    public WordRange Range(Dictionary<string, object> arguments)
    {
        return arguments.Count == 0
            ? Content : throw new WordError(WordError.Refused, "Range n'est accepté que sans début ni fin.");
    }

    public void Activate(Dictionary<string, object> arguments)
    {
        documents.Activate(this);
    }

    /// <summary>Enregistre un DOCX dans le fichier ouvert, sauf si aucun changement ne serait perdu.</summary>
    public void Save(Dictionary<string, object> arguments)
    {
        if (ReadOnly)
        {
            throw NeedsAnotherName();
        }
        // Word réécrit un .doc de l'ancien format même si Saved vaut True : SaveAs2 le refuse.
        if (!Saved || !HasFile || FullName == OldFormatFile)
        {
            SaveAs2(arguments);
        }
    }

    // L'ancien nom de SaveAs2, sans son dernier argument. Word a enregistré les mêmes documents avec les deux.
    public void SaveAs(Dictionary<string, object> arguments)
    {
        SaveAs2(arguments);
    }

    public void SaveAs2(Dictionary<string, object> arguments)
    {
        string name = Files.TakeName(arguments, "FileName");
        if (name == null && !HasFile)
        {
            throw new WordError(WordError.Refused, "Ce nouveau document n'a pas de fichier : donner un nom à SaveAs2.");
        }
        if (!arguments.ContainsKey("FileFormat"))
        {
            arguments["FileFormat"] = keepsFormat ? throw NeedsAFormat() : DocxFormat;
        }
        byte[] content = Ask(() => session.Save(identifier, "SaveAs2", arguments));
        if (Convert.ToInt32(arguments["FileFormat"]) == PdfFormat)
        {
            WritePdf(name ?? throw new WordError(PdfNotSaved, "Un PDF a besoin d'un nom."), content, PdfNotSaved);
        }
        else
        {
            // Le proxy n'accepte que des formats qui donnent un DOCX : 12, et 16, le format par défaut de Word.
            WriteDocx(name == null ? FullName : Files.Resolve(name, 0x800A1420, ".docx"), content);
        }
    }

    public void ExportAsFixedFormat(Dictionary<string, object> arguments)
    {
        string name = Files.TakeName(arguments, "OutputFileName");
        WritePdf(name, Ask(() => session.Save(identifier, "ExportAsFixedFormat", arguments)), WordError.Failure);
    }

    /// <summary>Imprime le document tel qu'il est, et rend la main quand Windows a reçu toutes ses pages.</summary>
    public void PrintOut(Dictionary<string, object> arguments)
    {
        if (!documents.HasWindow(this))
        {
            throw new WordError(0x800A11FD, "Ce document a été ouvert avec Visible=False : Word ne l'imprime pas.");
        }
        foreach (string name in new[] { "OutputFileName", "ActivePrinterMacGX" })
        {
            // Même pour être refusé, un nom de fichier ou d'imprimante ne part pas au proxy.
            if (!string.IsNullOrEmpty(Files.TakeName(arguments, name)))
            {
                throw new WordError(WordError.Refused, name + " n'est accepté que vide.");
            }
        }
        var (pdf, settings) = Ask(() => session.Print(identifier, arguments));
        // Un document perd son nom si son PDF est enregistré avant lui : voir WritePdf.
        Printing.Print(pdf, settings, Name == "" ? "Document" : Name, Application.ChosenPrinter);
    }

    public void Close(Dictionary<string, object> arguments)
    {
        CompleteSaveChanges(arguments, Saved);
        Ask(() => session.Close(identifier, arguments));
        IsClosed = true;
    }

    /// <summary>
    /// Donne à SaveChanges, s'il est omis, la valeur qui n'enregistre rien. Refuse si un changement serait perdu :
    /// Word ouvrirait une fenêtre, ou enregistrerait sans question dans le fichier ouvert.
    /// </summary>
    internal static void CompleteSaveChanges(Dictionary<string, object> arguments, bool isSaved)
    {
        if (arguments.ContainsKey("SaveChanges"))
        {
            return;
        }
        if (!isSaved)
        {
            throw new WordError(WordError.Refused, "Un changement n'est pas enregistré : donner SaveChanges=0.");
        }
        arguments["SaveChanges"] = 0;
    }

    internal void CloseWithoutSaving()
    {
        Close(new Dictionary<string, object> { ["SaveChanges"] = 0 });
    }

    internal bool Replace(Dictionary<string, object> arguments)
    {
        bool found = Ask(() => session.Replace(identifier, arguments));
        Saved &= !found;
        return found;
    }

    /// <summary>Cherche à partir de la sélection, sans rien remplacer.</summary>
    internal bool Find(Dictionary<string, object> arguments)
    {
        return Ask(() => session.Find(identifier, arguments));
    }

    /// <summary>Ramène la sélection au début du document.</summary>
    internal void GoToStart(Dictionary<string, object> arguments)
    {
        Ask(() => session.GoToStart(identifier, arguments));
    }

    /// <summary>Tape un texte à la place de celui que la sélection a trouvé. Un texte vide ne change rien.</summary>
    internal void TypeText(Dictionary<string, object> arguments)
    {
        Ask(() => session.TypeText(identifier, arguments));
        Saved &= arguments["Text"] is "";
    }

    protected override void CheckAlive()
    {
        if (IsClosed)
        {
            throw new WordError(WordError.Closed, "Le document est fermé.");
        }
    }

    /// <summary>Écrit un DOCX. Comme dans Word, c'est ensuite lui qui est ouvert, et non plus le modèle.</summary>
    void WriteDocx(string path, byte[] content)
    {
        WordDocument owner = documents.Find(path);
        if ((owner != null && owner != this) || documents.IsTemplate(path))
        {
            throw new WordError(0x800A1421, "Ce fichier est celui d'un autre document ouvert, ou son modèle.");
        }
        if (owner == this && ReadOnly)
        {
            throw NeedsAnotherName();
        }
        documents.ProtectOldFormat(path);
        if (owner == null && documents.Hold(path))
        {
            throw Files.Busy(path);
        }
        Files.Write(path, content);
        if (SameName(System.IO.Path.GetExtension(path), ".doc"))
        {
            Journal.Remark("DOCX écrit sous un nom en .doc : un logiciel qui attend l'ancien format ne le lira pas.");
        }
        FullName = path;
        ReadOnly = false;
        Saved = true;
        keepsFormat = false;
    }

    WordError NeedsAFormat()
    {
        string advice = OldFormatFile == null
            ? "un DOTX : donner FileFormat=12"
            : "un .doc dans l'ancien format : donner FileFormat=12 et un autre nom";
        return new WordError(WordError.Refused, "Word en ferait " + advice + " à SaveAs2.");
    }

    static WordError NeedsAnotherName()
    {
        return new WordError(0x800A1423, "Le document est ouvert en lecture seule : lui donner un autre nom.");
    }

    void WritePdf(string name, byte[] content, uint error)
    {
        string path = Files.Resolve(name, error, ".pdf");
        if (documents.Hold(path) || documents.IsTemplate(path))
        {
            throw new WordError(error, "Ce fichier est celui d'un document ouvert, ou son modèle.");
        }
        documents.ProtectOldFormat(path);
        try
        {
            Files.Write(path, content);
        }
        catch (WordError failure)
        {
            throw new WordError(error, failure.Message);
        }
        if (!HasFile)
        {
            // Dans Word, un document sans fichier perd alors son nom.
            FullName = "";
        }
    }

    /// <summary>
    /// Fait une demande au proxy. S'il a perdu le document, celui-ci est fermé ici aussi : le même fichier peut alors
    /// être ouvert de nouveau.
    /// </summary>
    T Ask<T>(Func<T> request)
    {
        try
        {
            return request();
        }
        catch (WordError failure) when (failure.LosesDocument)
        {
            IsClosed = true;
            throw;
        }
    }

    void Ask(Action request)
    {
        Ask<object>(() =>
        {
            request();
            return null;
        });
    }
}
