using System;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Threading;

// Sans cette ligne, .NET imite ses versions d'avant la 4.5.
[assembly: TargetFramework(".NETFramework,Version=v4.8")]

namespace OfficeComutator;

/// <summary>
/// Le programme que Windows lance quand une application cliente demande Comutator.Application, ou Word.Application
/// une fois register-as-word.cmd lancé.
/// Chaque processus sert un seul objet Application, donc une seule session.
/// </summary>
static class Program
{
    /// <summary>L'objet Application a été demandé.</summary>
    public static readonly ManualResetEvent Requested = new ManualResetEvent(false);

    /// <summary>L'objet Application a été quitté, ou n'a pas pu être créé : le programme va s'arrêter.</summary>
    public static readonly ManualResetEvent Ended = new ManualResetEvent(false);

    /// <summary>Lève l'erreur de Word si l'application cliente l'a déjà quitté.</summary>
    public static void CheckNotEnded()
    {
        if (Ended.WaitOne(0))
        {
            throw new WordError(WordError.Gone, "L'application a été quittée.");
        }
    }

    [MTAThread]
    static void Main()
    {
        Journal.Started(Build.Version);
        new RegistrationServices().RegisterTypeForComClients(typeof(WordApplication),
            RegistrationClassContext.LocalServer, RegistrationConnectionType.SingleUse);
        // Lancé à la main, personne ne lui demandera rien.
        if (Requested.WaitOne(TimeSpan.FromMinutes(1)))
        {
            Ended.WaitOne();
            ComObject.WaitForCurrentCall();
            // Le temps que la dernière réponse parte.
            Thread.Sleep(500);
        }
    }
}
