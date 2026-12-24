using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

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

    /// <summary>Donne le chemin complet d'un fichier. Comme dans Word, un nom relatif part de « Documents ».</summary>
    public static string Resolve(string name)
    {
        if (!plainName.IsMatch(name))
        {
            throw new WordError(
                WordError.Refused, "Nom de fichier vide, trop long, ou d'une forme jamais comparée à Word.");
        }
        return Path.GetFullPath(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), name));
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

    /// <summary>Écrit un fichier en entier, ou laisse intact celui qu'il devait remplacer.</summary>
    public static void Write(string name, byte[] content)
    {
        string temporary = Path.Combine(
            Path.GetDirectoryName(name), "~" + Path.ChangeExtension(Path.GetRandomFileName(), ".tmp"));
        try
        {
            File.WriteAllBytes(temporary, content);
            if (!MoveFileEx(temporary, name, ReplaceExisting))
            {
                throw new IOException("Fichier impossible à remplacer.", Marshal.GetHRForLastWin32Error());
            }
        }
        catch
        {
            Discard(temporary);
            throw;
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

    /// <summary>Efface un fichier temporaire. S'il résiste, l'erreur utile reste celle qui l'a laissé là.</summary>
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

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool MoveFileEx(string source, string target, int options);
}
