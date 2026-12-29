using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>Les options de Word que l'adaptateur COM connaît.</summary>
[ClassInterface(ClassInterfaceType.None)]
public sealed class WordOptions : ComObject
{
    internal WordOptions() : base(typeof(Options))
    {
    }

    /// <summary>Se relit, sans autre effet : PrintOut attend toujours que Windows ait reçu les pages.</summary>
    public bool PrintBackground { get; set; } = true;
}
