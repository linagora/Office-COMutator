using System;
using System.Runtime.InteropServices;
using EXCEPINFO = System.Runtime.InteropServices.ComTypes.EXCEPINFO;

namespace OfficeComutator;

/// <summary>Une erreur pour l'application cliente, avec le code que Word donnerait.</summary>
sealed class WordError : Exception
{
    /// <summary>Word ne répond plus : quitté, arrêté ou injoignable.</summary>
    public const uint Gone = 0x800706BA;

    public const uint Closed = 0x80010108;

    /// <summary>Une panne. C'est aussi ce que Word répond quand il ne peut pas exporter un PDF.</summary>
    public const uint Failure = 0x80004005;

    /// <summary>Une demande refusée, faute de garantie d'un résultat identique à Word.</summary>
    public const uint Refused = 0x80004001;

    const int ExceptionOccurred = unchecked((int)0x80020009);

    public WordError(uint code, string message, Exception cause = null) : base(message, cause)
    {
        HResult = unchecked((int)code);
        Direct = code is Gone or Closed || code >> 16 == 0x8002;
    }

    public uint Code => unchecked((uint)HResult);

    /// <summary>
    /// L'erreur est rendue telle quelle, et non dans une exception. Word le fait quand il a quitté, quand le document
    /// est fermé et quand un appel est mal formé (0x8002....).
    /// </summary>
    public bool Direct { get; set; }

    /// <summary>Le proxy a fermé le document, ou ne le connaît plus.</summary>
    public bool LosesDocument { get; set; }

    /// <summary>Fait de toute autre erreur une panne, qui garde l'erreur d'origine.</summary>
    public static WordError From(Exception exception)
    {
        return exception as WordError
            ?? new WordError(Failure, "Erreur imprévue de l'adaptateur COM : voir son journal.", exception);
    }

    /// <summary>Donne l'erreur telle quelle, ou remplit une exception qui porte son code.</summary>
    public int Report(IntPtr exception)
    {
        if (Direct)
        {
            return HResult;
        }
        if (exception != IntPtr.Zero)
        {
            Marshal.StructureToPtr(new EXCEPINFO
            {
                bstrSource = "Microsoft Word",
                bstrDescription = Message,
                scode = HResult,
            }, exception, false);
        }
        return ExceptionOccurred;
    }
}

/// <summary>
/// Un membre de Word toujours refusé, quels que soient ses arguments. Son interface le décrit pour que l'application
/// cliente en reçoive la raison, et la classe ne le donne pas.
/// </summary>
[AttributeUsage(AttributeTargets.Method)]
sealed class RefusedAttribute : Attribute
{
    public RefusedAttribute(string reason)
    {
        Reason = reason;
    }

    public string Reason { get; }
}
