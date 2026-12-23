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
    readonly WordDocument document;

    internal WordFind(WordDocument document) : base(typeof(Find))
    {
        this.document = document;
    }

    public WordReplacement Replacement { get; } = new WordReplacement();

    public void ClearFormatting(Dictionary<string, object> arguments)
    {
        // L'application cliente ne peut chercher aucune mise en forme : il n'y a rien à effacer.
    }

    public bool Execute(Dictionary<string, object> arguments)
    {
        return document.Replace(arguments);
    }
}

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordReplacement : ComObject
{
    internal WordReplacement() : base(typeof(Replacement))
    {
    }

    public void ClearFormatting(Dictionary<string, object> arguments)
    {
        // Ici non plus, il n'y a rien à effacer.
    }
}
