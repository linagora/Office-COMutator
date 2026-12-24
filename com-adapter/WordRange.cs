using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeComutator;

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordRange : ComObject
{
    internal WordRange(WordDocument document) : base(typeof(Range))
    {
        Find = new WordFind(document);
    }

    public WordFind Find { get; }
}

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordFind : ComObject
{
    // Les arguments d'Execute qui sont aussi des propriétés, dans l'ordre où Word les lit.
    static readonly string[] settings =
    {
        "FindText", "MatchCase", "MatchWholeWord", "MatchWildcards", "MatchSoundsLike", "MatchAllWordForms", "Forward",
        "Wrap", "Format", "ReplaceWith",
    };

    readonly WordDocument document;
    int wrap;

    internal WordFind(WordDocument document) : base(typeof(Find))
    {
        this.document = document;
    }

    public string Text { get; set; } = "";

    public bool MatchCase { get; set; }

    public bool MatchWholeWord { get; set; }

    public bool MatchWildcards { get; set; }

    public bool MatchSoundsLike { get; set; }

    public bool MatchAllWordForms { get; set; }

    public bool Forward { get; set; } = true;

    public int Wrap
    {
        get => wrap;
        set => wrap = value is 0 or 1 or 2
            ? value : throw new WordError(0x800A1200, "Wrap ne peut valoir que 0, 1 ou 2.");
    }

    public bool Format { get; set; }

    public WordReplacement Replacement { get; } = new WordReplacement();

    public void ClearFormatting(Dictionary<string, object> arguments)
    {
        // L'application cliente ne peut chercher aucune mise en forme : il n'y a rien à effacer.
    }

    /// <summary>Écrit les arguments reçus dans les propriétés, puis remplace avec toutes les propriétés.</summary>
    public bool Execute(Dictionary<string, object> arguments)
    {
        foreach (string name in settings)
        {
            ComObject owner = name == "ReplaceWith" ? Replacement : this;
            string property = name is "FindText" or "ReplaceWith" ? "Text" : name;
            if (arguments.TryGetValue(name, out object value))
            {
                owner.Write(property, value, isTyped: false);
            }
            arguments[name] = owner.Read(property);
        }
        return document.Replace(arguments);
    }
}

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordReplacement : ComObject
{
    string text = "";

    internal WordReplacement() : base(typeof(Replacement))
    {
    }

    public string Text
    {
        get => text;
        set
        {
            // Quand Word refuse une valeur trop longue, il a déjà oublié la précédente.
            text = "";
            text = value.Length < 256
                ? value : throw new WordError(0x800A16DE, "La valeur de remplacement dépasse 255 caractères.");
        }
    }

    public void ClearFormatting(Dictionary<string, object> arguments)
    {
        // Ici non plus, il n'y a rien à effacer.
    }
}
