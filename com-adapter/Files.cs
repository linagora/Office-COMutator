using System;
using System.IO;
using System.Runtime.InteropServices;

namespace OfficeComutator;

/// <summary>Les fichiers du poste. Un nom peut citer un patient : il ne va ni au proxy, ni au journal.</summary>
static class Files
{
    const int ReplaceExisting = 1;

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
