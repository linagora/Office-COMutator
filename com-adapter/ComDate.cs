using System;
using System.Reflection;
using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>
/// Une date reçue, telle que COM la note : des jours depuis le 30 décembre 1899, et l'heure en fraction. .NET
/// l'arrondirait à la milliseconde, et refuserait les dates impossibles.
/// </summary>
sealed class ComDate
{
    const int AccountSettings = 0x400;

    readonly double days;

    public ComDate(double days)
    {
        // D'une date qui n'est pas un nombre, Windows ne fait pas le même texte sur ARM64 et sur x64.
        this.days = !double.IsNaN(days)
            ? days : throw new WordError(WordError.Refused, "Cette date n'est pas un nombre.");
    }

    /// <summary>Refuse une date, sauf là où Word en fait un texte que l'adaptateur COM sait écrire aussi.</summary>
    public static object Check(ICustomAttributeProvider receiver, object value)
    {
        return value is not ComDate || receiver.IsDefined(typeof(TakesDateAttribute), false)
            ? value : throw new WordError(WordError.Refused, "Une date ne peut être qu'une valeur de remplacement.");
    }

    /// <summary>
    /// Donne le texte qu'en fait Word, selon les réglages régionaux du compte, et renvoie le code d'erreur de Windows.
    /// Word ne tient pas compte de la langue que l'application cliente annonce avec son appel.
    /// </summary>
    public int ToText(out object text)
    {
        int code = VarBstrFromDate(days, AccountSettings, 0, out string written);
        text = written;
        return code;
    }

    [DllImport("oleaut32.dll")]
    static extern int VarBstrFromDate(
        double date, int locale, int flags, [MarshalAs(UnmanagedType.BStr)] out string text);
}

/// <summary>Une date donnée ici devient le même texte qu'avec Word. Partout ailleurs, elle est refusée.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Parameter)]
sealed class TakesDateAttribute : Attribute
{
}
