using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>Un objet rendu par un document, inutilisable une fois celui-ci fermé.</summary>
public abstract class DocumentPart : ComObject
{
    readonly WordDocument document;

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
/// La sélection d'un document, au début du corps. Rien ne la déplace ici : y remplacer toutes les occurrences revient
/// donc à le faire dans Content.
/// </summary>
[ClassInterface(ClassInterfaceType.None)]
public sealed class WordSelection : DocumentPart
{
    internal WordSelection(WordDocument document, FindState state) : base(typeof(Selection), document)
    {
        Find = new WordFind(document, state);
    }

    public WordFind Find { get; }
}

/// <summary>Les réglages d'une recherche, et son dernier résultat.</summary>
sealed class FindState
{
    readonly bool isOfSelection;
    public string Text = "", ReplaceWith = "";
    public bool MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike, MatchAllWordForms, Format;
    public bool Forward = true;
    public int Wrap;

    public FindState(bool isOfSelection = false)
    {
        this.isOfSelection = isOfSelection;
    }

    public bool Found { get; private set; }

    /// <summary>Note le résultat d'une recherche, puis oublie Wrap si elle part de la sélection, comme Word.</summary>
    public void Finish(bool found)
    {
        Found = found;
        if (isOfSelection)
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

    readonly WordDocument document;
    readonly FindState state;

    internal WordFind(WordDocument document, FindState state) : base(typeof(Find), document)
    {
        this.document = document;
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
        // Comme dans Word, une erreur laisse Found et Wrap tels quels.
        state.Finish(document.Replace(arguments));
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
