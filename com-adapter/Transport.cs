using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Threading;

namespace OfficeComutator;

/// <summary>Porte les demandes d'une session jusqu'au proxy, et renvoie celles qu'une coupure a interrompues.</summary>
sealed class Transport
{
    // Plus long que COMUTATOR_MAX_OPERATION_SECONDS : le proxy a le temps de dire qu'une opération a trop duré.
    const int MaxExchangeMilliseconds = 70000;
    const int MaxOutageMilliseconds = 30000;

    readonly string address;
    readonly string token = Settings.Read("COMUTATOR_TOKEN");

    static Transport()
    {
        // Sinon chaque petite demande attend, avant de partir, une invitation du proxy ou un accusé de réception.
        ServicePointManager.Expect100Continue = false;
        ServicePointManager.UseNagleAlgorithm = false;
        // Ni le jeton ni les documents ne passent par le proxy web de Windows. Dit avant la première demande : sinon
        // .NET le cherche, et Windows garde deux clés de registre au nom de ce programme.
        WebRequest.DefaultWebProxy = null;
    }

    public Transport(string path)
    {
        address = new Uri(Settings.ReadAddress("COMUTATOR_URL"), path).AbsoluteUri;
    }

    /// <summary>
    /// Envoie une demande et renvoie la réponse. Interrompue, la demande est renvoyée telle quelle pendant 30
    /// secondes : grâce à son numéro, le proxy ne l'exécute pas deux fois.
    /// </summary>
    public (byte[] Content, WebHeaderCollection Headers) Send(
        string method, string path, byte[] content, int? number = null)
    {
        var outage = Stopwatch.StartNew();
        bool wasConnected = false;
        string cause = null;
        while (true)
        {
            HttpWebRequest request = Prepare(method, path, number);
            Stream stream = null;
            // Un délai pour tout l'échange : ceux de .NET recommencent à chaque lecture.
            using var limit = new Timer(_ => request.Abort());
            limit.Change(Math.Max(0, MaxOutageMilliseconds - outage.ElapsedMilliseconds), Timeout.Infinite);
            try
            {
                stream = request.GetRequestStream();
                limit.Change(MaxExchangeMilliseconds, Timeout.Infinite);
                return Exchange(request, stream, content);
            }
            catch (Exception exception) when (exception is WebException or IOException or ObjectDisposedException)
            {
                if (stream != null && !wasConnected)
                {
                    // Le proxy était là jusqu'à cette première coupure.
                    wasConnected = true;
                    outage.Restart();
                }
                WebExceptionStatus? status = (exception as WebException)?.Status;
                // Un essai arrêté faute de temps n'apprend rien de plus que les précédents.
                cause = status == WebExceptionStatus.RequestCanceled && cause != null
                    ? cause : status?.ToString() ?? exception.GetType().Name;
            }
            if (outage.ElapsedMilliseconds >= MaxOutageMilliseconds)
            {
                int seconds = MaxOutageMilliseconds / 1000;
                throw new WordError(WordError.Gone, $"Le proxy ne répond pas depuis {seconds} secondes : {cause}.");
            }
            Thread.Sleep(250);
        }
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
        // Le proxy noterait comme une erreur une connexion encore ouverte à l'arrêt du programme. /quit ferme celle des
        // appels. /alive peut en ouvrir une autre, que rien ne fermerait ensuite.
        request.KeepAlive = path is not ("/quit" or "/alive");
        // Ni le jeton ni les documents ne partent vers une autre adresse que celle du réglage.
        request.AllowAutoRedirect = false;
        return request;
    }

    static (byte[] Content, WebHeaderCollection Headers) Exchange(
        HttpWebRequest request, Stream stream, byte[] content)
    {
        using HttpWebResponse response = SendContent(request, stream, content);
        var answer = new MemoryStream();
        response.GetResponseStream().CopyTo(answer);
        if (answer.Length < response.ContentLength)
        {
            // .NET ne dit pas qu'il manque la fin d'une réponse d'erreur.
            throw new EndOfStreamException();
        }
        return response.StatusCode == HttpStatusCode.OK
            ? (answer.ToArray(), response.Headers) : throw ReadError(response, answer.ToArray());
    }

    static HttpWebResponse SendContent(HttpWebRequest request, Stream stream, byte[] content)
    {
        try
        {
            using (stream)
            {
                stream.Write(content, 0, content.Length);
            }
            return (HttpWebResponse)request.GetResponse();
        }
        catch (WebException exception) when (exception.Response is HttpWebResponse)
        {
            return (HttpWebResponse)exception.Response;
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
