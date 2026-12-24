using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>Un document ouvert. Son contenu est dans le service ; seuls les fichiers sont sur ce poste.</summary>
[ClassInterface(ClassInterfaceType.None)]
public sealed class WordDocument : ComObject
{
    readonly Session session;
    readonly string identifier;

    internal WordDocument(Session session, byte[] template) : base(typeof(_Document))
    {
        this.session = session;
        identifier = session.Open(template);
    }

    internal bool IsClosed { get; private set; }

    // Comme dans Word, chaque lecture donne un nouvel objet, donc une recherche neuve.
    public WordRange Content => new WordRange(this);

    public void SaveAs2(Dictionary<string, object> arguments)
    {
        WriteFile("SaveAs2", "FileName", arguments);
    }

    public void ExportAsFixedFormat(Dictionary<string, object> arguments)
    {
        WriteFile("ExportAsFixedFormat", "OutputFileName", arguments);
    }

    public void Close(Dictionary<string, object> arguments)
    {
        session.Close(identifier, arguments);
        IsClosed = true;
    }

    internal bool Replace(Dictionary<string, object> arguments)
    {
        return session.Replace(identifier, arguments);
    }

    protected override void CheckAlive()
    {
        if (IsClosed)
        {
            throw new WordError(WordError.Closed, "Le document est fermé.");
        }
    }

    /// <summary>Demande le document au proxy, sans le nom du fichier, puis l'écrit.</summary>
    void WriteFile(string method, string nameArgument, Dictionary<string, object> arguments)
    {
        var name = (string)arguments[nameArgument];
        arguments.Remove(nameArgument);
        Files.Write(name, session.Save(identifier, method, arguments));
    }
}
