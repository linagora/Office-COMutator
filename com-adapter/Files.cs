using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;

namespace OfficeComutator;

/// <summary>Les fichiers du poste. Un nom peut citer un patient : il ne va ni au proxy, ni au journal.</summary>
static class Files
{
    const int ReplaceExisting = 1;
    const int SharingViolation = unchecked((int)0x80070020);

    // Comme dans Word : au plus 255 caractères, et pas de nom réduit à son extension. Ni signe interdit par Windows, ni
    // barre à la fin, ni chemin qui dépend du lecteur ou du dossier courant.
    static readonly Regex plainName = new Regex(
        @"^(?!.{256}|(.*[\\/])?\.[^\\/.]*\z)([A-Za-z]:[\\/]|[\\/]{2}|(?![\\/]))[^<>:""|?*\x00-\x1F]+(?<![\\/])\z");

    /// <summary>Retire des arguments le nom d'un fichier, et le renvoie, ou null s'il est omis.</summary>
    public static string TakeName(Dictionary<string, object> arguments, string argument)
    {
        bool isOmitted = !arguments.TryGetValue(argument, out object value);
        arguments.Remove(argument);
        return isOmitted || value is string
            ? (string)value : throw new WordError(0x80020005, argument + " n'est pas un texte.");
    }

    /// <summary>
    /// Refuse un nom de fichier ou d'imprimante, sauf vide. Même pour être refusé, il ne part pas au proxy.
    /// </summary>
    public static void RefuseName(Dictionary<string, object> arguments, string argument)
    {
        if (!string.IsNullOrEmpty(TakeName(arguments, argument)))
        {
            throw new WordError(WordError.Refused, argument + " n'est accepté que vide.");
        }
    }

    /// <summary>
    /// Donne le chemin complet d'un fichier. Comme dans Word, un nom relatif part de « Documents », et l'extension
    /// n'est ajoutée qu'à un nom sans aucun point.
    /// </summary>
    public static string Resolve(string name, uint error, string extension = "")
    {
        if (!plainName.IsMatch(name))
        {
            throw new WordError(error, "Nom de fichier vide, trop long, ou d'une forme jamais comparée à Word.");
        }
        return Path.GetFullPath(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            Path.GetFileName(name).Contains(".") ? name : name + extension));
    }

    /// <summary>Lit un modèle, même si un autre programme est en train de le modifier.</summary>
    public static byte[] Read(string path)
    {
        try
        {
            using FileStream file = OpenToRead(path);
            return new BinaryReader(file).ReadBytes((int)file.Length);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            throw Directory.Exists(path) ? Fail(path, 0x800A154F, 0x800A1436, "Le modèle est un dossier.")
                : exception is UnauthorizedAccessException
                    ? Fail(path, 0x800A17AA, 0x800A1066, "Ce compte n'a pas le droit de lire le modèle.")
                : exception.HResult == SharingViolation
                    ? Fail(path, 0x800A1551, 0x800A1066, "Un autre programme empêche de lire le modèle.")
                : Fail(path, 0x800A1436, 0x800A1066, "Le modèle est absent.");
        }
    }

    /// <summary>Dit si ce compte a le droit d'écrire dans un fichier, sans rien y changer.</summary>
    public static bool CanWrite(string path)
    {
        try
        {
            using var file = new FileStream(
                path, FileMode.Open, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
            return true;
        }
        catch (UnauthorizedAccessException)
        {
            return false;
        }
        catch (IOException)
        {
            // Un autre programme tient le fichier : c'est à l'enregistrement que l'application cliente l'apprendra.
            return true;
        }
    }

    /// <summary>Écrit un fichier en entier, ou laisse intact celui qu'il devait remplacer.</summary>
    public static void Write(string path, byte[] content)
    {
        string folder = Path.GetDirectoryName(path);
        string temporary = Path.Combine(folder, "~" + Path.ChangeExtension(Path.GetRandomFileName(), ".tmp"));
        try
        {
            File.WriteAllBytes(temporary, content);
            if (!MoveFileEx(temporary, path, ReplaceExisting))
            {
                throw new FileInfo(path) switch
                {
                    { Exists: false } => Fail(path, 0x800A1424, 0x800A1771, "Fichier impossible à créer."),
                    { IsReadOnly: true } =>
                        Fail(path, 0x800A1423, 0x800A1771, "Le fichier à remplacer est en lecture seule."),
                    _ => Busy(path),
                };
            }
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            throw Directory.Exists(folder)
                ? Fail(path, 0x800A1424, 0x800A1771, "Le dossier de sortie est plein, ou interdit en écriture.")
                : new WordError(0x800A1420, "Le dossier de sortie est absent.");
        }
        finally
        {
            Discard(temporary);
        }
    }

    /// <summary>L'erreur de Word quand le fichier à remplacer est ouvert, par lui ou par un autre programme.</summary>
    public static WordError Busy(string path)
    {
        return Fail(path, 0x800A14E9, 0x800A1551, "Fichier impossible à remplacer : déjà ouvert, ou protégé.");
    }

    /// <summary>Dit si deux noms mènent au même fichier, comme un nom sur le disque et un nom sur un partage.</summary>
    public static bool AreSame(string first, string second)
    {
        if (first.Equals(second, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }
        var identity = Identify(first);
        return identity != null && identity == Identify(second);
    }

    /// <summary>Donne le volume et le numéro d'un fichier, ou null s'il n'est pas lisible ou pas numéroté.</summary>
    static (uint Volume, ulong Number)? Identify(string path)
    {
        try
        {
            using FileStream file = OpenToRead(path);
            // BY_HANDLE_FILE_INFORMATION, vu comme treize nombres.
            var information = new uint[13];
            if (!GetFileInformationByHandle(file.SafeFileHandle, information))
            {
                return null;
            }
            ulong number = (ulong)information[11] << 32 | information[12];
            // Dans MS-FSCC (« 64-bit file ID »), ces deux valeurs disent que le fichier n'a pas de numéro unique.
            return number is 0 or ulong.MaxValue ? null : (information[7], number);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    static FileStream OpenToRead(string path)
    {
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
    }

    /// <summary>
    /// Word ne donne pas les mêmes codes pour un fichier d'un partage réseau, même nommé par la lettre d'un lecteur.
    /// </summary>
    static WordError Fail(string path, uint code, uint codeOnShare, string message)
    {
        bool isOnShare = path.StartsWith(@"\\") || new DriveInfo(path).DriveType == DriveType.Network;
        return new WordError(isOnShare ? codeOnShare : code, message);
    }

    /// <summary>Efface ce qui reste d'un fichier temporaire. S'il résiste, l'erreur utile est celle d'avant.</summary>
    static void Discard(string temporary)
    {
        try
        {
            File.Delete(temporary);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
        }
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    static extern bool MoveFileEx(string source, string target, int options);

    [DllImport("kernel32.dll")]
    static extern bool GetFileInformationByHandle(SafeFileHandle file, [Out] uint[] information);
}
