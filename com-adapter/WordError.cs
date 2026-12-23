using System;
using System.Runtime.InteropServices;
using EXCEPINFO = System.Runtime.InteropServices.ComTypes.EXCEPINFO;

namespace OfficeComutator;

/// <summary>Une erreur pour l'application cliente, avec le code que Word donnerait.</summary>
sealed class WordError : Exception
{
    /// <summary>Word ne répond plus : quitté, arrêté ou injoignable.</summary>
    public const uint Gone = 0x800706BA;

    /// <summary>Une panne qui n'a pas d'équivalent chez Word.</summary>
    public const uint Failure = 0x80004005;

    const int ExceptionOccurred = unchecked((int)0x80020009);

    public WordError(uint code, string message, Exception cause = null) : base(message, cause)
    {
        HResult = unchecked((int)code);
    }

    public uint Code => unchecked((uint)HResult);

    /// <summary>Fait de toute autre erreur une panne, qui garde l'erreur d'origine.</summary>
    public static WordError From(Exception exception)
    {
        return exception as WordError
            ?? new WordError(Failure, "Erreur imprévue de l'adaptateur COM : voir son journal.", exception);
    }

    /// <summary>
    /// Donne l'erreur comme Word : telle quelle s'il a quitté ou si l'appel est mal formé (0x8002....), sinon dans une
    /// exception qui porte son code.
    /// </summary>
    public int Report(IntPtr exception)
    {
        if (Code == Gone || Code >> 16 == 0x8002)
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
