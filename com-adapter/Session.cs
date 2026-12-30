using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text.RegularExpressions;

namespace OfficeComutator;

/// <summary>Une session du proxy, qui tient lieu d'un Word ouvert. Échanges décrits dans docs/api.md.</summary>
sealed class Session
{
    readonly Transport transport;
    int operations;

    public Session()
    {
        var identifier = new byte[16];
        using (var random = RandomNumberGenerator.Create())
        {
            random.GetBytes(identifier);
        }
        transport = new Transport("/v1/sessions/" + BitConverter.ToString(identifier).Replace("-", ""));
        // L'adaptateur COM annonce sa version : le service refuse celle qu'il ne garantit pas, avec les deux numéros.
        var answer = transport.Send("PUT", "", Json.Write(new { application = "word", version = Build.Version }));
        RefuseAnOlderService(answer.Content);
    }

    /// <summary>
    /// Refuse un service dont la version est plus ancienne que celle de l'adaptateur COM : une mise à jour d'un poste
    /// commence toujours par le service. Le service garantit sa propre version et la précédente ; il a donc déjà
    /// refusé un adaptateur trop récent, mais un service d'avant ce contrôle, lui, aurait répondu quand même.
    /// </summary>
    static void RefuseAnOlderService(byte[] answer)
    {
        Json.Read<Dictionary<string, string>>(answer).TryGetValue("version", out string service);
        if (IsOlder(service, Build.Version))
        {
            throw new WordError(WordError.Failure, $"Le service est en version {service}, l'adaptateur en version "
                + $"{Build.Version} ; mettez à jour le service d'abord.");
        }
    }

    /// <summary>Dit si la première version est plus ancienne que la seconde, sur le couple majeur.mineur.</summary>
    static bool IsOlder(string first, string second)
    {
        (int, int)? less = Pair(first), more = Pair(second);
        return less.HasValue && more.HasValue && less.Value.CompareTo(more.Value) < 0;
    }

    /// <summary>Le couple (majeur, mineur) d'un numéro de version, ou rien s'il est mal formé.</summary>
    static (int, int)? Pair(string version)
    {
        Match found = Regex.Match(version ?? "", @"^(\d+)\.(\d+)\.\d+$");
        return found.Success
            ? ((int, int)?)(int.Parse(found.Groups[1].Value), int.Parse(found.Groups[2].Value)) : null;
    }

    /// <summary>Dit au proxy que l'application cliente est toujours là, même si elle ne demande rien.</summary>
    public void StayAlive()
    {
        transport.Send("POST", "/alive", new byte[0]);
    }

    /// <summary>
    /// Ouvre un document avec le contenu d'un modèle, par cette méthode de Documents. Renvoie son identifiant, et dit
    /// si l'original est dans l'ancien format de Word. Du nom du modèle, le proxy ne reçoit que l'extension, et
    /// seulement si elle annonce une sorte de document Word.
    /// </summary>
    public (string Identifier, bool IsOldFormat) Open(string method, string path, byte[] template)
    {
        string extension = Path.GetExtension(path).TrimStart('.').ToLowerInvariant();
        string announced = extension is "docx" or "dotx" or "docm" or "dotm" ? "&extension=" + extension : "";
        var answer = Json.Read<Dictionary<string, object>>(Perform("documents?method=" + method + announced, template));
        return ((string)answer["document"], (bool)answer["old_format"]);
    }

    /// <summary>Remplace dans le corps d'un document, et dit si le texte cherché a été trouvé.</summary>
    public bool Replace(string document, Dictionary<string, object> arguments)
    {
        return SearchOrReplace(document, "replace", arguments);
    }

    /// <summary>Cherche un texte à partir de la sélection d'un document, et dit s'il a été trouvé.</summary>
    public bool Find(string document, Dictionary<string, object> arguments)
    {
        return SearchOrReplace(document, "find", arguments);
    }

    /// <summary>Ramène la sélection au début d'un document.</summary>
    public void GoToStart(string document, Dictionary<string, object> arguments)
    {
        Perform("documents/" + document + "/home", WriteArguments(arguments));
    }

    /// <summary>Tape un texte à la place de celui que la sélection d'un document a trouvé.</summary>
    public void TypeText(string document, Dictionary<string, object> arguments)
    {
        Perform("documents/" + document + "/type", WriteArguments(arguments));
    }

    /// <summary>Renvoie le contenu du fichier que cette méthode de Word écrirait.</summary>
    public byte[] Save(string document, string method, Dictionary<string, object> arguments)
    {
        arguments["method"] = method;
        return Perform("documents/" + document + "/save", WriteArguments(arguments));
    }

    /// <summary>Renvoie le document dans un PDF, et ce qu'il faut en imprimer.</summary>
    public (byte[] Pdf, PrintSettings Settings) Print(string document, Dictionary<string, object> arguments)
    {
        var (pdf, headers) = Exchange("documents/" + document + "/print", WriteArguments(arguments));
        return (pdf, Json.Read<PrintSettings>(headers["Print-Settings"]));
    }

    public void Close(string document, Dictionary<string, object> arguments)
    {
        Perform("documents/" + document + "/close", WriteArguments(arguments));
    }

    public void Quit(Dictionary<string, object> arguments)
    {
        Perform("quit", WriteArguments(arguments));
    }

    bool SearchOrReplace(string document, string operation, Dictionary<string, object> arguments)
    {
        byte[] answer = Perform("documents/" + document + "/" + operation, WriteArguments(arguments));
        return (bool)Json.Read<Dictionary<string, object>>(answer)["found"];
    }

    /// <summary>Refuse une valeur vide : le proxy la prendrait pour un argument omis, et Word non.</summary>
    static byte[] WriteArguments(Dictionary<string, object> arguments)
    {
        string empty = arguments.Keys.FirstOrDefault(name => arguments[name] is null or DBNull);
        return empty == null
            ? Json.Write(arguments) : throw new WordError(WordError.Refused, empty + " a une valeur vide : l'omettre.");
    }

    byte[] Perform(string operation, byte[] content)
    {
        return Exchange(operation, content).Content;
    }

    (byte[] Content, WebHeaderCollection Headers) Exchange(string operation, byte[] content)
    {
        operations++;
        return transport.Send("POST", "/" + operation, content, operations);
    }
}
