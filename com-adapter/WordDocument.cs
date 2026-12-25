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

    internal WordDocument(WordDocuments documents, Session session, string path, bool isReadOnly, byte[] template)
        : base(typeof(_Document))
    {
        this.documents = documents;
        this.session = session;
        FullName = path;
        ReadOnly = isReadOnly;
        identifier = session.Open(template);
    }

    public string Name => System.IO.Path.GetFileName(FullName);

    public string Path => System.IO.Path.GetDirectoryName(FullName);

    public string FullName { get; private set; }

    public bool ReadOnly { get; private set; }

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
        if (!Saved)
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
        if (!arguments.ContainsKey("FileFormat"))
        {
            arguments["FileFormat"] = DocxFormat;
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

    public void Close(Dictionary<string, object> arguments)
    {
        CompleteSaveChanges(arguments, Saved);
        Ask<object>(() =>
        {
            session.Close(identifier, arguments);
            return null;
        });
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
        if (owner != null && owner != this)
        {
            throw new WordError(0x800A1421, "Ce fichier est celui d'un autre document ouvert.");
        }
        if (owner == this && ReadOnly)
        {
            throw NeedsAnotherName();
        }
        if (owner == null && documents.Hold(path))
        {
            throw Files.Busy(path);
        }
        Files.Write(path, content);
        FullName = path;
        ReadOnly = false;
        Saved = true;
    }

    static WordError NeedsAnotherName()
    {
        return new WordError(0x800A1423, "Le document est ouvert en lecture seule : lui donner un autre nom.");
    }

    void WritePdf(string name, byte[] content, uint error)
    {
        string path = Files.Resolve(name, error, ".pdf");
        if (documents.Hold(path))
        {
            throw new WordError(error, "Ce fichier est celui d'un document ouvert.");
        }
        try
        {
            Files.Write(path, content);
        }
        catch (WordError failure)
        {
            throw new WordError(error, failure.Message);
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
}
