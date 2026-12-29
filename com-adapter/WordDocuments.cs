using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace OfficeComutator;

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordDocuments : ComObject
{
    readonly Session session;

    // Comme dans Word, le dernier ouvert vient en premier. De même pour le dernier activé. Un document fermé y reste
    // jusqu'à l'ajout suivant.
    readonly List<WordDocument> byOpening = new List<WordDocument>(), byActivation = new List<WordDocument>();

    // Le numéro du dernier nouveau document : « Document2 » est le deuxième.
    int lastNumber;

    internal WordDocuments(WordApplication application, Session session) : base(typeof(Documents))
    {
        Application = application;
        this.session = session;
    }

    internal WordApplication Application { get; }

    public object _NewEnum => new DocumentWalk(Opened);

    public int Count => Opened.Count();

    IEnumerable<WordDocument> Opened => byOpening.Where(document => !document.IsClosed);

    /// <summary>Le document actif, ou null.</summary>
    internal WordDocument Active => byActivation.Find(document => !document.IsClosed);

    /// <summary>Tout fermer ne perdrait aucun changement.</summary>
    internal bool AreSaved => Opened.All(document => document.Saved);

    /// <summary>Donne un document ouvert par son nom, par son chemin complet, ou par sa place à partir de 1.</summary>
    public WordDocument Item(Dictionary<string, object> arguments)
    {
        object index = arguments["Index"];
        // Word prend aussi pour un nom un nombre trop grand pour être une place.
        if (index is string or long and > int.MaxValue)
        {
            string name = index.ToString();
            // Word ne trouve pas un document qui a perdu son nom : voir WordDocument.WritePdf.
            WordDocument named = name == "" ? null
                : Opened.FirstOrDefault(one => SameName(one.Name, name) || SameName(one.FullName, name));
            return named ?? throw new WordError(0x800A1040, "Aucun document ouvert ne porte ce nom.");
        }
        var place = (int)ConvertLikeWord(index, typeof(int), isTyped: false);
        return Opened.ElementAtOrDefault(place - 1)
            ?? throw new WordError(0x800A1735, "Aucun document ouvert n'a cette place.");
    }

    /// <summary>Ouvre un document. Rend celui qui est déjà ouvert si c'est le même fichier.</summary>
    public WordDocument Open(Dictionary<string, object> arguments)
    {
        string name = Files.TakeName(arguments, "FileName");
        CheckCompared(arguments);
        if (name == "")
        {
            // Word non plus n'ouvre rien et ne rend pas d'erreur.
            return null;
        }
        string path = Files.Resolve(name, WordError.Refused);
        if (IsTemplate(path))
        {
            throw new WordError(WordError.Refused, "Un document ouvert a ce fichier pour modèle : le fermer d'abord.");
        }
        WordDocument document = Find(path);
        if (document == null || IsTrue(arguments, "Revert"))
        {
            byte[] template = Files.Read(path);
            document?.CloseWithoutSaving();
            bool isReadOnly = IsTrue(arguments, "ReadOnly") || !Files.CanWrite(path);
            var (identifier, isOldFormat) = session.Open("Open", path, template);
            document = new WordDocument(this, session, identifier, path, isOldFormat) { ReadOnly = isReadOnly };
        }
        return Show(document, arguments);
    }

    /// <summary>Crée un document d'après un modèle. Il n'a pas de fichier tant qu'il n'est pas enregistré.</summary>
    public WordDocument Add(Dictionary<string, object> arguments)
    {
        string name = Files.TakeName(arguments, "Template");
        CheckCompared(arguments);
        if (string.IsNullOrEmpty(name))
        {
            throw new WordError(WordError.Refused, "Documents.Add n'est accepté qu'avec un modèle.");
        }
        string path = Files.Resolve(name, WordError.Refused);
        if (!Path.IsPathRooted(name) || !Path.HasExtension(path))
        {
            // Word cherche ailleurs un nom sans dossier, et cherche un DOTX si le nom n'a pas d'extension.
            throw new WordError(WordError.Refused, "Donner le chemin complet du modèle, avec son extension.");
        }
        if (Hold(path))
        {
            // Word en copierait aussi les changements qui ne sont pas enregistrés.
            throw new WordError(WordError.Refused, "Ce modèle est ouvert comme document : le fermer d'abord.");
        }
        string identifier = session.Open("Add", path, ReadTemplate(path)).Identifier;
        lastNumber++;
        var document = new WordDocument(this, session, identifier, "Document" + lastNumber) { Template = path };
        return Show(document, arguments);
    }

    /// <summary>Lit le modèle d'un nouveau document. Presque toute erreur devient alors « fichier absent ».</summary>
    static byte[] ReadTemplate(string path)
    {
        try
        {
            return Files.Read(path);
        }
        catch (WordError failure) when (failure.Code is not (0x800A17AA or 0x800A1551))
        {
            throw new WordError(0x800A1436, failure.Message);
        }
    }

    /// <summary>Garde un document parmi ceux qui sont ouverts, et le rend actif sauf si Visible est faux.</summary>
    WordDocument Show(WordDocument document, Dictionary<string, object> arguments)
    {
        if (!byOpening.Contains(document))
        {
            byOpening.RemoveAll(one => one.IsClosed);
            byOpening.Insert(0, document);
        }
        if (IsTrue(arguments, "Visible", otherwise: true))
        {
            Activate(document);
        }
        return document;
    }

    /// <summary>Dit si un document aurait une fenêtre dans Word. Un document caché n'en a qu'une fois activé.</summary>
    internal bool HasWindow(WordDocument document)
    {
        return byActivation.Contains(document);
    }

    internal void Activate(WordDocument document)
    {
        byActivation.RemoveAll(one => one == document || one.IsClosed);
        byActivation.Insert(0, document);
    }

    /// <summary>Renvoie le document ouvert depuis ce fichier, ou enregistré dedans. Null s'il n'y en a pas.</summary>
    internal WordDocument Find(string path)
    {
        return Opened.FirstOrDefault(document => SameName(document.FullName, path));
    }

    /// <summary>Dit si un document ouvert vient de ce fichier, même sous un autre nom.</summary>
    internal bool Hold(string path)
    {
        return Opened.Any(document => document.HasFile && Files.AreSame(document.FullName, path));
    }

    /// <summary>Dit si un document ouvert a été créé d'après ce fichier. Word protège alors un DOTX.</summary>
    internal bool IsTemplate(string path)
    {
        return Opened.Any(document => document.Template != null && Files.AreSame(document.Template, path));
    }

    /// <summary>
    /// Refuse d'écrire sur un .doc de l'ancien format, que le service ne sait pas écrire, tant que le document qui en
    /// vient est ouvert. Peu importe lequel est enregistré, et si le premier l'a déjà été sous un autre nom.
    /// </summary>
    internal void ProtectOldFormat(string path)
    {
        if (Opened.Any(document => document.OldFormatFile != null && Files.AreSame(document.OldFormatFile, path)))
        {
            throw new WordError(WordError.Refused, "Un .doc ouvert n'est jamais remplacé : donner un autre nom.");
        }
    }

    static bool IsTrue(Dictionary<string, object> arguments, string name, bool otherwise = false)
    {
        return arguments.TryGetValue(name, out object value) ? Convert.ToBoolean(value) : otherwise;
    }

    /// <summary>Refuse une valeur dont l'effet sur le document n'a pas été relevé dans Word.</summary>
    static void CheckCompared(Dictionary<string, object> arguments)
    {
        string unknown = arguments.Keys.FirstOrDefault(argument => !WasCompared(argument, arguments[argument]));
        if (unknown != null)
        {
            throw new WordError(WordError.Refused, unknown + " a une valeur jamais comparée à Word.");
        }
    }

    static bool WasCompared(string argument, object value)
    {
        object[] compared = argument switch
        {
            "ReadOnly" or "AddToRecentFiles" or "Visible" or "NoEncodingDialog" =>
                new object[] { true, false, -1, 0, 1 },
            "Revert" => new object[] { true, false, 0, 1 },
            "ConfirmConversions" or "OpenAndRepair" or "NewTemplate" => new object[] { false, 0 },
            "Format" or "Encoding" or "DocumentDirection" or "DocumentType" => new object[] { 0 },
            _ => new object[] { "" },
        };
        // VBScript donne ses nombres sur seize bits.
        return compared.Contains(value is short number ? (int)number : value);
    }
}
