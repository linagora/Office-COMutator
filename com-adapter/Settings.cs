using System;
using System.IO;
using System.Linq;

namespace OfficeComutator;

/// <summary>Les réglages de l'adaptateur COM. Ils sont dans un fichier du profil, car le jeton est un secret.</summary>
static class Settings
{
    public static readonly string Folder = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Office-COMutator");

    public static string Read(string name)
    {
        string[] lines;
        try
        {
            lines = File.ReadAllLines(Path.Combine(Folder, "adapter.env"));
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            throw new WordError(0x80070002, "Le fichier de réglages adapter.env est absent ou illisible.");
        }
        string line = lines.LastOrDefault(one => one.StartsWith(name + "=", StringComparison.Ordinal))
            ?? throw new WordError(0x80070057, name + " est absent de adapter.env.");
        return line.Substring(name.Length + 1).Trim();
    }

    public static Uri ReadAddress(string name)
    {
        return Uri.TryCreate(Read(name), UriKind.Absolute, out Uri address) && address.Scheme.StartsWith("http")
            ? address : throw new WordError(0x80070057, name + " doit être une adresse en http://.");
    }
}
