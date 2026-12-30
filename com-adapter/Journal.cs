using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace OfficeComutator;

/// <summary>
/// Le journal des appels COM : une ligne JSON par appel, sans valeur, texte, chemin, jeton ni identifiant de session.
/// </summary>
static class Journal
{
    // Le fichier précédent est gardé : 10 Mo en tout.
    const long MaxBytes = 5 * 1024 * 1024;

    static readonly string path = Path.Combine(Settings.Folder, "adapter.log");
    static readonly int process = Process.GetCurrentProcess().Id;

    // Ce que l'appel en cours ajoute à sa ligne. Il n'y en a jamais deux à la fois.
    static readonly Dictionary<string, object> notes = new Dictionary<string, object>();

    /// <summary>Exécute un appel et le note. Toute erreur qui en sort est une WordError.</summary>
    public static T Record<T>(string wordObject, string member, Func<T> call)
    {
        var watch = Stopwatch.StartNew();
        Dictionary<string, object> entry = Describe(wordObject, member);
        notes.Clear();
        try
        {
            return call();
        }
        catch (Exception exception)
        {
            WordError failure = WordError.From(exception);
            AddFailure(entry, failure);
            throw failure;
        }
        finally
        {
            foreach (string name in notes.Keys.Where(name => !entry.ContainsKey(name)))
            {
                entry[name] = notes[name];
            }
            entry["seconds"] = Math.Round(watch.Elapsed.TotalSeconds, 3);
            Write(entry);
        }
    }

    /// <summary>Ajoute un nombre à la ligne de l'appel en cours.</summary>
    public static void Note(string name, int count)
    {
        notes[name] = count;
    }

    /// <summary>Ajoute une remarque à la ligne de l'appel en cours. En cas d'échec, l'erreur prend sa place.</summary>
    public static void Remark(string message)
    {
        notes["message"] = message;
    }

    /// <summary>Note un appel refusé avant d'être exécuté.</summary>
    public static void Write(string wordObject, string member, WordError failure)
    {
        Dictionary<string, object> entry = Describe(wordObject, member);
        AddFailure(entry, failure);
        Write(entry);
    }

    /// <summary>Note le démarrage de l'adaptateur COM, avec sa version.</summary>
    public static void Started(string version)
    {
        Write(new Dictionary<string, object> { ["event"] = "start", ["version"] = version });
    }

    static Dictionary<string, object> Describe(string wordObject, string member)
    {
        return new Dictionary<string, object> { ["object"] = wordObject, ["member"] = member, ["result"] = "ok" };
    }

    static void AddFailure(Dictionary<string, object> entry, WordError failure)
    {
        entry["result"] = "0x" + failure.Code.ToString("X8");
        entry["message"] = failure.Message;
        if (failure.InnerException != null)
        {
            // Sans son message, qui peut citer un chemin ou une valeur.
            entry["error"] = failure.InnerException.GetType().Name;
            entry["at"] = failure.InnerException.StackTrace;
        }
    }

    /// <summary>Ajoute une ligne. Un journal impossible à écrire ne fait échouer aucun appel.</summary>
    static void Write(Dictionary<string, object> entry)
    {
        // Sans InvariantCulture, l'année serait celle du calendrier du poste : 2569 en Thaïlande.
        entry["time"] = DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss.fff'+00:00'", CultureInfo.InvariantCulture);
        entry["process"] = process;
        byte[] line = Encoding.UTF8.GetBytes(new JavaScriptSerializer().Serialize(entry) + "\n");
        for (int attempt = 0; attempt < 100; attempt++)
        {
            try
            {
                Directory.CreateDirectory(Settings.Folder);
                using var file = new FileStream(path, FileMode.OpenOrCreate, FileAccess.Write, FileShare.Read);
                if (file.Length > MaxBytes)
                {
                    File.Copy(path, path + ".1", true);
                    file.SetLength(0);
                }
                file.Seek(0, SeekOrigin.End);
                file.Write(line, 0, line.Length);
                return;
            }
            catch (IOException exception) when (exception.HResult == unchecked((int)0x80070020))
            {
                // Un autre adaptateur COM écrit.
                Thread.Sleep(10);
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                return;
            }
        }
    }
}
