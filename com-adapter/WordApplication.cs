using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;

namespace OfficeComutator;

/// <summary>L'objet Application de Word. Il ouvre une session dès sa création.</summary>
[Guid("1762140F-8029-4FD8-AB7F-DADEFFE8C068"), ClassInterface(ClassInterfaceType.None)]
public sealed class WordApplication : ComObject
{
    readonly Session session;
    bool visible;
    int displayAlerts;

    public WordApplication() : base(typeof(_Application))
    {
        Program.Requested.Set();
        try
        {
            session = Journal.Record(Name, "CreateInstance", () => new Session());
            Documents = new WordDocuments(session);
        }
        catch (WordError)
        {
            Program.Ended.Set();
            throw;
        }
        new Thread(StayUntilEnded) { IsBackground = true }.Start();
    }

    public bool Visible
    {
        get => visible;
        set
        {
            visible = value;
            if (visible)
            {
                Journal.Remark("Réglé à True : aucune fenêtre ne s'affiche.");
            }
        }
    }

    public int DisplayAlerts
    {
        get => displayAlerts;
        set => displayAlerts = value is 0 or -1 or -2
            ? value : throw new WordError(0x800A16D3, "DisplayAlerts ne peut valoir que 0, -1 ou -2.");
    }

    public WordDocuments Documents { get; }

    public void Quit(Dictionary<string, object> arguments)
    {
        WordDocument.CompleteSaveChanges(arguments, Documents.IsModified);
        session.Quit(arguments);
        Program.Ended.Set();
    }

    /// <summary>Garde la session tant que l'application cliente n'a pas quitté, même si elle ne demande rien.</summary>
    void StayUntilEnded()
    {
        while (!Program.Ended.WaitOne(TimeSpan.FromMinutes(1)))
        {
            StayAlive();
        }
    }

    void StayAlive()
    {
        try
        {
            session.StayAlive();
        }
        catch (Exception exception)
        {
            // Le programme continue. Si la panne dure, le prochain appel la dira à l'application cliente.
            Journal.Write(Name, "StayAlive", WordError.From(exception));
        }
    }
}
