using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>Un objet rendu par un document, inutilisable une fois celui-ci fermé.</summary>
public abstract class DocumentPart : ComObject
{
    protected readonly WordDocument document;

    internal DocumentPart(Type description, WordDocument document) : base(description)
    {
        this.document = document;
    }

    protected override void CheckAlive()
    {
        if (document.IsClosed)
        {
            throw new WordError(0x800A16C1, "Le document est fermé.");
        }
    }
}

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordRange : DocumentPart
{
    internal WordRange(WordDocument document) : base(typeof(Range), document)
    {
        Find = new WordFind(document, new FindState());
    }

    public WordFind Find { get; }
}

/// <summary>
/// La sélection d'un document, dont le service connaît la place : au début, sur le dernier texte qu'elle a trouvé, ou
/// juste après celui qu'elle a tapé.
/// </summary>
[ClassInterface(ClassInterfaceType.None)]
public sealed class WordSelection : DocumentPart
{
    internal WordSelection(WordDocument document, FindState state) : base(typeof(Selection), document)
    {
        Find = new WordFind(document, state);
    }

    public WordFind Find { get; }

    public void HomeKey(Dictionary<string, object> arguments)
    {
        document.GoToStart(arguments);
    }

    public void TypeText(Dictionary<string, object> arguments)
    {
        document.TypeText(arguments);
    }
}

/// <summary>Les réglages d'une recherche, et son dernier résultat.</summary>
sealed class FindState
{
    public string Text = "", ReplaceWith = "";
    public bool MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike, MatchAllWordForms, Format;
    public bool Forward = true;
    public int Wrap;

    public FindState(bool isOfSelection = false)
    {
        IsOfSelection = isOfSelection;
    }

    public bool IsOfSelection { get; }

    public bool Found { get; private set; }

    /// <summary>
    /// Note le résultat d'une recherche, puis remet Wrap à 0 si elle part de la sélection. Word ne le fait pas toujours
    /// quand elle est ailleurs qu'au début du document, mais le service y refuse Wrap=1.
    /// </summary>
    public void Finish(bool found)
    {
        Found = found;
        if (IsOfSelection)
        {
            Wrap = 0;
        }
    }
}

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordFind : DocumentPart
{
    // Les arguments d'Execute qui sont aussi des propriétés, dans l'ordre où Word les lit.
    static readonly string[] settings =
    {
        "FindText", "MatchCase", "MatchWholeWord", "MatchWildcards", "MatchSoundsLike", "MatchAllWordForms", "Forward",
        "Wrap", "Format", "ReplaceWith",
    };

    readonly FindState state;

    internal WordFind(WordDocument document, FindState state) : base(typeof(Find), document)
    {
        this.state = state;
        Replacement = new WordReplacement(document, state);
    }

    public string Text { get => state.Text; set => state.Text = value; }

    public bool MatchCase { get => state.MatchCase; set => state.MatchCase = value; }

    public bool MatchWholeWord { get => state.MatchWholeWord; set => state.MatchWholeWord = value; }

    public bool MatchWildcards { get => state.MatchWildcards; set => state.MatchWildcards = value; }

    public bool MatchSoundsLike { get => state.MatchSoundsLike; set => state.MatchSoundsLike = value; }

    public bool MatchAllWordForms { get => state.MatchAllWordForms; set => state.MatchAllWordForms = value; }

    public bool Forward { get => state.Forward; set => state.Forward = value; }

    public int Wrap
    {
        get => state.Wrap;
        set => state.Wrap = value is 0 or 1 or 2
            ? value : throw new WordError(0x800A1200, "Wrap ne peut valoir que 0, 1 ou 2.");
    }

    public bool Format { get => state.Format; set => state.Format = value; }

    public bool Found => state.Found;

    public WordReplacement Replacement { get; }

    public void ClearFormatting(Dictionary<string, object> arguments)
    {
        // L'application cliente ne peut chercher aucune mise en forme : il n'y a rien à effacer.
    }

    /// <summary>
    /// Écrit les arguments reçus dans les propriétés, puis remplace avec toutes les propriétés. Depuis la sélection, ne
    /// fait que chercher si l'appel ne demande aucun remplacement.
    /// </summary>
    public bool Execute(Dictionary<string, object> arguments)
    {
        // Comme dans Word, Replace omis vaut 0, ou 1 si ReplaceWith est donné. Le service refuse 1.
        bool replaces = arguments.TryGetValue("Replace", out object replace)
            ? replace is not (0 or (short)0) : arguments.ContainsKey("ReplaceWith");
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
        // Comme dans Word, une erreur laisse Found et Wrap tels quels.
        if (state.IsOfSelection && !replaces)
        {
            arguments.Remove("ReplaceWith");
            arguments.Remove("Replace");
            state.Finish(document.Find(arguments));
        }
        else
        {
            arguments["object"] = state.IsOfSelection ? "Selection" : "Content";
            state.Finish(document.Replace(arguments));
        }
        return Found;
    }
}

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordReplacement : DocumentPart
{
    readonly FindState state;

    internal WordReplacement(WordDocument document, FindState state) : base(typeof(Replacement), document)
    {
        this.state = state;
    }

    public string Text
    {
        get => state.ReplaceWith;
        set
        {
            // Quand Word refuse une valeur trop longue, il a déjà oublié la précédente.
            state.ReplaceWith = "";
            state.ReplaceWith = value.Length < 256
                ? value : throw new WordError(0x800A16DE, "La valeur de remplacement dépasse 255 caractères.");
        }
    }

    public void ClearFormatting(Dictionary<string, object> arguments)
    {
        // Ici non plus, il n'y a rien à effacer.
    }
}
