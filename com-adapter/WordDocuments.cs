using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;

namespace OfficeComutator;

[ClassInterface(ClassInterfaceType.None)]
public sealed class WordDocuments : ComObject
{
    readonly Session session;

    internal WordDocuments(Session session) : base(typeof(Documents))
    {
        this.session = session;
    }

    public WordDocument Open(Dictionary<string, object> arguments)
    {
        return new WordDocument(session, File.ReadAllBytes((string)arguments["FileName"]));
    }
}
