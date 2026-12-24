using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace OfficeComutator;

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordDocuments : ComObject
{
    readonly Session session;
    readonly List<WordDocument> opened = new List<WordDocument>();

    internal WordDocuments(Session session) : base(typeof(Documents))
    {
        this.session = session;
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
        WordDocument former = Find(path);
        if (former != null && !IsTrue(arguments, "Revert"))
        {
            return former;
        }
        byte[] template = Files.Read(path);
        former?.CloseWithoutSaving();
        var document = new WordDocument(this, session, path, IsTrue(arguments, "ReadOnly"), template);
        opened.RemoveAll(one => one.IsClosed);
        opened.Add(document);
        return document;
    }

    /// <summary>Un remplacement n'est encore dans aucun DOCX.</summary>
    internal bool IsModified => opened.Any(document => document.IsModified && !document.IsClosed);

    /// <summary>Renvoie le document ouvert depuis ce fichier, ou enregistré dedans. Null s'il n'y en a pas.</summary>
    internal WordDocument Find(string path)
    {
        return opened.Find(
            document => !document.IsClosed && document.FilePath.Equals(path, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Dit si un document ouvert vient de ce fichier, même sous un autre nom.</summary>
    internal bool Hold(string path)
    {
        return Find(path) != null
            || opened.Exists(document => !document.IsClosed && Files.AreSame(document.FilePath, path));
    }

    static bool IsTrue(Dictionary<string, object> arguments, string name)
    {
        return arguments.TryGetValue(name, out object value) && Convert.ToBoolean(value);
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
