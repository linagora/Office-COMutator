using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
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
        Send(WebRequest.CreateHttp(address), "PUT", new { application = "word" });
    }

    public void Quit(Dictionary<string, object> arguments)
    {
        Perform("quit", arguments);
    }

    byte[] Perform(string operation, object arguments)
    {
        HttpWebRequest request = WebRequest.CreateHttp(address + "/" + operation);
        operations++;
        request.Headers["Operation-Number"] = operations.ToString();
        // Encore ouverte à l'arrêt du programme, la connexion serait coupée net, ce que le proxy note comme une erreur.
        request.KeepAlive = operation != "quit";
        return Send(request, "POST", arguments);
    }

    byte[] Send(HttpWebRequest request, string method, object arguments)
    {
        byte[] content = Encoding.UTF8.GetBytes(new JavaScriptSerializer().Serialize(arguments));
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
        var error = new JavaScriptSerializer().Deserialize<Dictionary<string, Dictionary<string, string>>>(
            Encoding.UTF8.GetString(answer))["error"];
        return new WordError(Convert.ToUInt32(error["code"], 16), error["message"]);
    }
}
