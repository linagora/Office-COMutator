using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace OfficeComutator;

/// <summary>Une session du proxy, qui tient lieu d'un Word ouvert. Échanges décrits dans docs/api.md.</summary>
sealed class Session
{
    // Plus long que COMUTATOR_MAX_OPERATION_SECONDS : le proxy a le temps de dire qu'une opération a trop duré.
    const int TimeoutMilliseconds = 70000;

    readonly Uri address;
    readonly string token = Settings.Read("COMUTATOR_TOKEN");
    int operations;

    static Session()
    {
        // Sinon chaque petite demande attend, avant de partir, une invitation du proxy ou un accusé de réception.
        ServicePointManager.Expect100Continue = false;
        ServicePointManager.UseNagleAlgorithm = false;
    }

    public Session()
    {
        var identifier = new byte[16];
        using (var random = RandomNumberGenerator.Create())
        {
            random.GetBytes(identifier);
        }
        address = new Uri(Settings.ReadAddress("COMUTATOR_URL"),
            "/v1/sessions/" + BitConverter.ToString(identifier).Replace("-", ""));
        Send(WebRequest.CreateHttp(address), "PUT", WriteJson(new { application = "word" }));
    }

    /// <summary>Ouvre un document avec le contenu d'un modèle, et renvoie son identifiant.</summary>
    public string Open(byte[] template)
    {
        return ReadJson<Dictionary<string, string>>(Perform("documents", template))["document"];
    }

    /// <summary>Remplace dans le corps d'un document, et dit si le texte cherché a été trouvé.</summary>
    public bool Replace(string document, Dictionary<string, object> arguments)
    {
        byte[] answer = Perform("documents/" + document + "/replace", WriteArguments(arguments));
        return (bool)ReadJson<Dictionary<string, object>>(answer)["found"];
    }

    /// <summary>Renvoie le contenu du fichier que cette méthode de Word écrirait.</summary>
    public byte[] Save(string document, string method, Dictionary<string, object> arguments)
    {
        arguments["method"] = method;
        return Perform("documents/" + document + "/save", WriteArguments(arguments));
    }

    public void Close(string document, Dictionary<string, object> arguments)
    {
        Perform("documents/" + document + "/close", WriteArguments(arguments));
    }

    public void Quit(Dictionary<string, object> arguments)
    {
        Perform("quit", WriteArguments(arguments));
    }

    /// <summary>Refuse une valeur vide : le proxy la prendrait pour un argument omis, et Word non.</summary>
    static byte[] WriteArguments(Dictionary<string, object> arguments)
    {
        string empty = arguments.Keys.FirstOrDefault(name => arguments[name] is null or DBNull);
        return empty == null
            ? WriteJson(arguments) : throw new WordError(WordError.Refused, empty + " a une valeur vide : l'omettre.");
    }

    static T ReadJson<T>(byte[] answer)
    {
        return new JavaScriptSerializer().Deserialize<T>(Encoding.UTF8.GetString(answer));
    }

    /// <summary>Écrit en ASCII. En UTF-8, la moitié d'un emoji deviendrait un autre caractère, sans erreur.</summary>
    static byte[] WriteJson(object content)
    {
        return Encoding.ASCII.GetBytes(Regex.Replace(new JavaScriptSerializer().Serialize(content), @"[^\x00-\x7F]",
            character => "\\u" + ((int)character.Value[0]).ToString("x4")));
    }

    byte[] Perform(string operation, byte[] content)
    {
        HttpWebRequest request = WebRequest.CreateHttp(address + "/" + operation);
        operations++;
        request.Headers["Operation-Number"] = operations.ToString();
        // Encore ouverte à l'arrêt du programme, la connexion serait coupée net, ce que le proxy note comme une erreur.
        request.KeepAlive = operation != "quit";
        return Send(request, "POST", content);
    }

    byte[] Send(HttpWebRequest request, string method, byte[] content)
    {
        request.Method = method;
        request.Headers["Authorization"] = "Bearer " + token;
        request.Timeout = request.ReadWriteTimeout = TimeoutMilliseconds;
        // Ni le jeton ni les documents ne partent vers une autre adresse que celle du réglage.
        request.Proxy = null;
        request.AllowAutoRedirect = false;
        using HttpWebResponse response = Exchange(request, content);
        var answer = new MemoryStream();
        response.GetResponseStream().CopyTo(answer);
        return response.StatusCode == HttpStatusCode.OK
            ? answer.ToArray() : throw ReadError(response, answer.ToArray());
    }

    static HttpWebResponse Exchange(HttpWebRequest request, byte[] content)
    {
        try
        {
            using (Stream stream = request.GetRequestStream())
            {
                stream.Write(content, 0, content.Length);
            }
            return (HttpWebResponse)request.GetResponse();
        }
        catch (WebException exception)
        {
            return exception.Response as HttpWebResponse
                ?? throw new WordError(WordError.Gone, "Le proxy ne répond pas : " + exception.Status + ".");
        }
    }

    static WordError ReadError(HttpWebResponse response, byte[] answer)
    {
        if (response.ContentType != "application/json")
        {
            return new WordError(WordError.Failure, "Ce n'est pas le proxy qui répond à l'adresse COMUTATOR_URL.");
        }
        Dictionary<string, string> error = ReadJson<Dictionary<string, Dictionary<string, string>>>(answer)["error"];
        return new WordError(Convert.ToUInt32(error["code"], 16), error["message"])
        {
            LosesDocument = error["id"] is "unknown-document" or "engine-failure" or "operation-timeout",
        };
    }
}
