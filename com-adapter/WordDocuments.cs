using System;
using System.Collections.Generic;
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

    internal WordDocuments(Session session) : base(typeof(Documents))
    {
        this.session = session;
    }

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
            return Opened.FirstOrDefault(one => SameName(one.Name, name) || SameName(one.FullName, name))
                ?? throw new WordError(0x800A1040, "Aucun document ouvert ne porte ce nom.");
        }
        var place = (int)ConvertLikeWord(index, typeof(int), isTyped: false);
        return Opened.ElementAtOrDefault(place - 1)
            ?? throw new WordError(0x800A1735, "Aucun document ouvert n'a cette place.");
    }

    /// <summary>Ouvre un document. Rend celui qui est déjà ouvert si c'est le même fichier.</summary>
    public WordDocument Open(Dictionary<string, object> arguments)
    {
        string name = Files.TakeName(arguments, "FileName");
        string unknown = arguments.Keys.FirstOrDefault(argument => !WasCompared(argument, arguments[argument]));
        if (unknown != null)
        {
            throw new WordError(WordError.Refused, unknown + " a une valeur jamais comparée à Word.");
        }
        if (name == "")
        {
            // Word non plus n'ouvre rien et ne rend pas d'erreur.
            return null;
        }
        string path = Files.Resolve(name, WordError.Refused);
        WordDocument document = Find(path);
        if (document == null || IsTrue(arguments, "Revert"))
        {
            byte[] template = Files.Read(path);
            document?.CloseWithoutSaving();
            bool isReadOnly = IsTrue(arguments, "ReadOnly") || !Files.CanWrite(path);
            document = new WordDocument(this, session, path, isReadOnly, template);
            byOpening.RemoveAll(one => one.IsClosed);
            byOpening.Insert(0, document);
        }
        if (IsTrue(arguments, "Visible", otherwise: true))
        {
            Activate(document);
        }
        return document;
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
        return Find(path) != null || Opened.Any(document => Files.AreSame(document.FullName, path));
    }

    static bool IsTrue(Dictionary<string, object> arguments, string name, bool otherwise = false)
    {
        return arguments.TryGetValue(name, out object value) ? Convert.ToBoolean(value) : otherwise;
    }

    /// <summary>Dit si probe_objects.py a relevé dans Word l'effet de cette valeur sur le document.</summary>
    static bool WasCompared(string argument, object value)
    {
        object[] compared = argument switch
        {
            "ReadOnly" or "AddToRecentFiles" or "Visible" or "NoEncodingDialog" =>
                new object[] { true, false, -1, 0, 1 },
            "Revert" => new object[] { true, false, 0, 1 },
            "ConfirmConversions" or "OpenAndRepair" => new object[] { false, 0 },
            "Format" or "Encoding" or "DocumentDirection" => new object[] { 0 },
            _ => new object[] { "" },
        };
        // VBScript donne ses nombres sur seize bits.
        return compared.Contains(value is short number ? (int)number : value);
    }
}
