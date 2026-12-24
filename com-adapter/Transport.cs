using System;
using System.Collections.Generic;
using System.IO;
using System.Net;

namespace OfficeComutator;

/// <summary>Porte les demandes d'une session jusqu'au proxy.</summary>
sealed class Transport
{
    // Plus long que COMUTATOR_MAX_OPERATION_SECONDS : le proxy a le temps de dire qu'une opération a trop duré.
    const int MaxExchangeMilliseconds = 70000;

    readonly string address;
    readonly string token = Settings.Read("COMUTATOR_TOKEN");

    static Transport()
    {
        // Sinon chaque petite demande attend, avant de partir, une invitation du proxy ou un accusé de réception.
        ServicePointManager.Expect100Continue = false;
        ServicePointManager.UseNagleAlgorithm = false;
    }

    public Transport(string path)
    {
        address = new Uri(Settings.ReadAddress("COMUTATOR_URL"), path).AbsoluteUri;
    }

    public byte[] Send(string method, string path, byte[] content, int? number = null)
    {
        using HttpWebResponse response = SendContent(Prepare(method, path, number), content);
        var answer = new MemoryStream();
        response.GetResponseStream().CopyTo(answer);
        return response.StatusCode == HttpStatusCode.OK
            ? answer.ToArray() : throw ReadError(response, answer.ToArray());
    }

    HttpWebRequest Prepare(string method, string path, int? number)
    {
        HttpWebRequest request = WebRequest.CreateHttp(address + path);
        request.Method = method;
        request.Headers["Authorization"] = "Bearer " + token;
        if (number != null)
        {
            request.Headers["Operation-Number"] = number.ToString();
        }
        request.Timeout = request.ReadWriteTimeout = MaxExchangeMilliseconds;
        // Encore ouverte à l'arrêt du programme, la connexion serait coupée net, ce que le proxy note comme une erreur.
        request.KeepAlive = path != "/quit";
        // Ni le jeton ni les documents ne partent vers une autre adresse que celle du réglage.
        request.Proxy = null;
        request.AllowAutoRedirect = false;
        return request;
    }

    static HttpWebResponse SendContent(HttpWebRequest request, byte[] content)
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
        Dictionary<string, string> error = Json.Read<Dictionary<string, Dictionary<string, string>>>(answer)["error"];
        return new WordError(Convert.ToUInt32(error["code"], 16), error["message"])
        {
            LosesDocument = error["id"] is "unknown-document" or "engine-failure" or "operation-timeout",
        };
    }
}
